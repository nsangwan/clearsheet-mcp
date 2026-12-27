export { BillingLedgerDO } from "./billing/ledger-do";
export { SheetAdvisorAgent } from "./agent/sheet-advisor-agent";
import { handleAuditRoutes } from "./audit/routes";
import { validate, packs, publicPacks, receiptProof } from "./billing/polar";
import { fulfill, verifyWebhookHmac } from "./billing/webhooks";
import { emitOps, OPS_APP, type OpsEventPayload } from "./opsTelemetry";
import { verify } from "./engine/evaluator";
import { check, workbook } from "./engine/spec";
import { render, report } from "./engine/chartRenderer";
import { hash, writeXlsx } from "./engine/xlsxWriter";
import {
  rpc,
  upgradeInfo as upgradeGuide,
  upgradeLinks,
  supported,
  manifest,
  serverCard,
  badInput,
  inputRule,
  minimalWorkbookExample,
  minimalChartExample,
  normalizeWorkbookInput,
  chartInput,
  type Action,
} from "./mcp";
import server from "../server.json";
import { z } from "zod";
import { isDeepStrictEqual } from "node:util";
import revenue from "../public/sample.json";
import close from "../public/month-end.json";
import broken from "../public/broken-formula.json";

import { capture, formulaCodes, sendFeedback } from "./evals";
const samples = [revenue, close, broken];
const root = server.websiteUrl;
const mcpEndpoint = server.remotes[0].url;
const publicConfig = {
  ok: true,
  app: OPS_APP,
  version: server.version,
  websiteUrl: root,
  mcpEndpoint,
  discovery: {
    mcpManifest: root + "/.well-known/mcp.json",
    serverCard: root + "/.well-known/mcp/server-card.json",
    serverJson: root + "/server.json",
    llmsTxt: root + "/llms.txt",
  },
  endpoints: {
    verify: root + "/api/v1/verify",
    compile: root + "/api/v1/compile",
    chart: root + "/api/v1/chart",
    balance: root + "/api/v1/credits/balance",
    recover: upgradeGuide.receiptLookup,
    redeem: root + "/api/v1/credits/redeem",
  },
  pricing: {
    freeCredits: 0,
    compileCostCredits: 1,
    verifyCostCredits: 0,
    chartCostCredits: 0,
    sampleCompileCostCredits: 0,
    packs: publicPacks,
  },
};
const llmsTxt = [
  "# ClearSheet",
  "",
  "> " + server.description,
  "",
  "## MCP Server",
  "- Endpoint (Streamable HTTP): " + mcpEndpoint,
  "- Manifest: " + root + "/.well-known/mcp.json",
  "- Server Card: " + root + "/.well-known/mcp/server-card.json",
  "- Registry Metadata: " + root + "/server.json",
  "",
  "## REST API",
  "- Config & Pricing: GET " + root + "/api/v1/config",
  "- Verify formulas (free): POST " + root + "/api/v1/verify",
  "- Compile cached .xlsx (1 credit; unmodified samples free): POST " +
    root +
    "/api/v1/compile",
  "- Render SVG chart (free): POST " + root + "/api/v1/chart",
  "- Check credit balance: GET " + root + "/api/v1/credits/balance",
  "- Recover a pack with your workspace token, orderId and email: POST " +
    upgradeGuide.receiptLookup,
  "- Redeem Polar license key: POST " + root + "/api/v1/credits/redeem",
  "",
  "## Pricing & Credits",
  "- Free tier: formula verification, SVG charts, and built-in samples are always free.",
  ...publicPacks.map(
    (p) =>
      `- ${p.id}: ${p.credits} credits for $${p.priceUsd} one-time — ${p.checkoutUrl}`,
  ),
  "- Wise B2B invoice: " + upgradeGuide.wiseB2bUrl,
  "- Redeem license keys via POST " +
    root +
    "/api/v1/credits/redeem with Authorization: Bearer <workspace-key> or at " +
    root +
    "/#credits.",
].join("\n");
const json = (data: unknown, status = 200) =>
  Response.json(data, { status, headers: { "Cache-Control": "no-store" } });
const failure = (
  error: string,
  status = 400,
  repairHint = "Check the input against the endpoint schema and retry.",
) =>
  json(
    {
      ok: false,
      error,
      creditsCharged: 0,
      ...([400, 409, 415].includes(status)
        ? { repairHint: repairHint + upgradeLinks, upgrade: upgradeGuide }
        : {}),
    },
    status,
  );
class TooLarge extends Error {}
async function bodyBytes(req: Request, limit = 512000) {
  if (Number(req.headers.get("content-length")) > limit) throw new TooLarge();
  const chunks: Uint8Array[] = [];
  let size = 0;
  if (req.body)
    for await (const b of req.body) {
      size += b.byteLength;
      if (size > limit) throw new TooLarge();
      chunks.push(b);
    }
  const bytes = new Uint8Array(size);
  let offset = 0;
  for (const chunk of chunks) {
    bytes.set(chunk, offset);
    offset += chunk.byteLength;
  }
  return bytes;
}
const checkoutCookie = "__Host-clearsheet_checkout";

// Stateless calls cannot rely on an earlier initialize request. Only send
// recognized product names, never arbitrary client metadata.
const mcpClients = [
  "claude-desktop",
  "claude-code",
  "claude-vscode",
  "claude-ai",
  "claude",
  "chatgpt",
  "codex-mcp-client",
  "codex",
  "cursor",
  "vscode",
  "cline",
  "windsurf",
  "gemini-cli",
  "mcp-inspector",
  "inspector",
  "mcp-remote",
];
function mcpClient(request: Request, name: unknown) {
  const explicit = name ?? request.headers.get("MCP-Client-Name");
  const product = explicit ?? request.headers.get("User-Agent")?.split(/[ /]/, 1)[0];
  if (typeof product !== "string") return "unknown";
  const normalized = product.toLowerCase();
  return mcpClients.includes(normalized) ? normalized : "unknown";
}

function humanBrowser(request: Request, navigation = false) {
  const { headers } = request;
  const url = new URL(request.url);
  if (url.origin !== root && !(url.hostname === "clearsheet.example" &&
    headers.get("x-ops-telemetry-test") === "1")) return false;
  const ref = URL.canParse(headers.get("Referer") ?? "")
    ? new URL(headers.get("Referer")!) : null;
  if (ref?.origin !== url.origin || (headers.has("Origin") && headers.get("Origin") !== url.origin)) return false;
  if (["qa", "internal", "preview", "sample", "replay"].some(key =>
    ref.searchParams.has(key) || url.searchParams.has(key))) return false;
  const ua = headers.get("User-Agent") ?? "";
  return (
    headers.get("X-PiStack-Internal") !== "1" &&
    !!headers.get("CF-Connecting-IP") &&
    (!navigation || (request.method === "GET" &&
      headers.get("Sec-Fetch-Mode") === "navigate" &&
      headers.get("Sec-Fetch-Dest") === "document" &&
      headers.get("Sec-Fetch-User") === "?1")) &&
    headers.get("Sec-Fetch-Site") === "same-origin" &&
    /^Mozilla\/5\.0\b/i.test(ua) &&
    !/bot|crawler|spider|preview|headless|lighthouse|slurp|facebookexternalhit|curl|wget|python|httpclient/i.test(
      ua,
    ) &&
    !["Purpose", "Sec-Purpose", "X-Purpose", "X-Moz"].some((name) =>
      /prefetch|prerender|preview/i.test(headers.get(name) ?? ""),
    ) &&
    (!navigation || !headers
      .get("Cookie")
      ?.split(";")
      .some((part) => part.trim() === checkoutCookie + "=1"))
  );
}

function trackExport(ctx: ExecutionContext, request: Request, stage: "export_attempt" | "export") {
  if (!humanBrowser(request)) return;
  const path = new URL(request.url).pathname;
  emitOps(ctx, request, {
    app: OPS_APP, kind: "funnel", stage,
    route: path.startsWith("/api/audit/") ? "/api/audit/export" : path,
  });
}

const worker = {
  async fetch(request, env, ctx): Promise<Response> {
    const url = new URL(request.url),
      path = url.pathname,
      method = request.method;
    if (path.startsWith("/agents/") || path.startsWith("/api/audit/")) {
      const auditResp = await handleAuditRoutes(request, env, stage => trackExport(ctx, request, stage));
      if (auditResp) return auditResp;
    }
    // A zero-balance preview offers an unlock link without compiling or losing the preview.
    if (path === "/api/v1/export-attempt" && method === "POST") {
      if (request.headers.get("Origin") !== url.origin) return failure("Origin rejected", 403);
      trackExport(ctx, request, "export_attempt");
      return new Response(null, { status: 204 });
    }
    if (path === "/api/price-feedback") {
      if (method !== "POST")
        return new Response(null, { status: 405, headers: { Allow: "POST" } });
      const origin = request.headers.get("Origin");
      if (origin && origin !== url.origin) return json({ ok: false }, 403);
      if (
        !/^application\/json(?:;|$)/i.test(
          request.headers.get("Content-Type") ?? "",
        )
      )
        return json({ ok: false }, 400);
      try {
        const status = await sendFeedback(
          await bodyBytes(request, 8192),
          env.OPS_EVAL_INGEST_TOKEN,
        );
        return json({ ok: status === 202 }, status);
      } catch (e) {
        return json({ ok: false }, e instanceof TooLarge ? 413 : 400);
      }
    }
    const checkout =
      /^\/(api\/)?checkout\/(cs5h|cs2k|10|29|pack10|polar)\/?$/i.exec(path);
    if (method === "HEAD" && !checkout) {
      const get = await worker.fetch(
        new Request(request, { method: "GET" }),
        env,
        ctx,
      );
      return new Response(null, get);
    }
    const event = (
      stage: Extract<OpsEventPayload, { kind: "funnel" }>["stage"],
      toolName?: string,
      clientName?: unknown,
    ) =>
      emitOps(ctx, request, {
        app: OPS_APP,
        kind: "funnel",
        stage,
        ...(toolName && {
          tool: toolName,
          client: mcpClient(request, clientName),
        }),
        route: path,
      });
    const friction = (
      rule: string,
      message: string,
      category: "billing" | "verifier_fail" = "verifier_fail",
    ) =>
      emitOps(ctx, request, {
        app: OPS_APP,
        kind: "friction",
        route: path,
        category,
        rule,
        message,
      });
    const inputFailure = (e: unknown) => {
      const message = badInput(e);
      if (
        [
          "/mcp",
          "/api/v1/verify",
          "/api/v1/compile",
          "/api/v1/chart",
          "/api/v1/credits/redeem",
          "/api/v1/credits/balance",
        ].includes(path)
      )
        friction("input_error", inputRule(e));
      return failure(
        message,
        400,
        path === "/api/v1/compile" || path === "/api/v1/verify"
          ? "Check the reported field. Send a non-empty sheets array with a name and rows or cells on each sheet. Verify for free before compiling."
          : undefined,
      );
    };
    try {
      if (
        (path === "/api/webhooks/polar" ||
          path === "/api/v1/credits/recover") &&
        method !== "POST"
      )
        return new Response(null, { status: 405, headers: { Allow: "POST" } });
      if (checkout) {
        if (method !== "GET" && method !== "HEAD")
          return new Response(null, {
            status: 405,
            headers: { Allow: "GET, HEAD" },
          });
        const alias = checkout[2].toLowerCase();
        const id = alias === "cs2k" || alias === "29" ? "CS2K" : "CS5H";
        const pack = packs[id];
        if (
          /^https:\/\/buy\.polar\.sh\/polar_cl_[a-zA-Z0-9]+$/.test(
            pack.polarUrl,
          )
        ) {
          const headers = new Headers({
            Location: pack.polarUrl + "?reference_id=" + crypto.randomUUID(),
            "Cache-Control": "no-store",
            "Referrer-Policy": "no-referrer",
          });
          if (humanBrowser(request, true)) {
            // Deduplicate even parallel navigations before a browser stores the cookie.
            ctx.waitUntil((async () => {
              const visitor = await hash("click:" + request.headers.get("CF-Connecting-IP") + ":" + request.headers.get("User-Agent"));
              if (await env.BILLING_LEDGER.getByName("global-v1").firstClick(visitor))
                event("upgrade_click");
            })().catch(() => {}));
            headers.set(
              "Set-Cookie",
              checkoutCookie +
                "=1; Max-Age=30; Path=/; HttpOnly; Secure; SameSite=Lax",
            );
          }
          return new Response(null, { status: 307, headers });
        }
        const invoice = upgradeGuide.wiseB2bUrl + id;
        if (checkout[1] && method === "HEAD")
          return new Response(null, { status: 503 });
        if (checkout[1])
          return json(
            { ok: false, error: "Checkout unavailable", wiseB2bUrl: invoice },
            503,
          );
        return new Response(
          method === "HEAD"
            ? null
            : `<!doctype html>
<html lang="en"><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1">
<title>ClearSheet credit packs</title><link rel="stylesheet" href="/style.css">
<main><h1>ClearSheet credit packs</h1>
<p>Card checkout is unavailable. Businesses can pay by Wise for ${pack.credits.toLocaleString("en-US")} credits ($${pack.priceUsd}).</p>
<p><a class="download primary" href="${invoice.replaceAll("&", "&amp;")}">Request a Wise invoice</a></p>
<a href="/#credits">Return to credit packs</a></main></html>`,
          {
            headers: {
              "Content-Type": "text/html; charset=utf-8",
              "Cache-Control": "no-store",
            },
          },
        );
      }
      if (method === "GET") {
        if (path === "/") {
          const page = await env.ASSETS.fetch(new URL("/index.html", url));
          const res = new Response(page.body, page);
          const isLocal = ["localhost", "127.0.0.1", "[::1]"].includes(url.hostname);
          const wsOrigins = isLocal
            ? "ws://localhost:* ws://127.0.0.1:* wss://clearsheet.pistacks.com"
            : "wss://clearsheet.pistacks.com";
          res.headers.set(
            "Content-Security-Policy",
            `default-src 'self'; script-src 'self' https://ops.pistacks.com https://static.cloudflareinsights.com; connect-src 'self' https://ops.pistacks.com https://cloudflareinsights.com ${wsOrigins}; img-src 'self' blob:; object-src 'none'; frame-ancestors 'none'; base-uri 'none'`,
          );
          // Local previews must not send pageviews to the production beacon.
          if (isLocal)
            return new HTMLRewriter()
              .on('script[src="https://ops.pistacks.com/beacon.js"]', {
                element(element) {
                  element.remove();
                },
              })
              .transform(res);
          return res;
        }
        if (
          [
            "/icon.svg",
            "/icon-400.png",
            "/style.css",
            "/app.js",
            "/import.js",
            "/audit.js",
            "/assets/chat-island.js",
            "/assets/chat-island.css",
            "/sample.json",
            "/month-end.json",
            "/broken-formula.json",
          ].includes(path)
        )
          return env.ASSETS.fetch(request);
        if (path === "/health")
          return json({ ok: true, version: server.version });
        if (path === "/server.json") return json(server);
        if (path === "/.well-known/mcp.json") return json(manifest);
        if (path === "/.well-known/mcp/server-card.json")
          return json(serverCard);
        if (path === "/api/v1/config") return json(publicConfig);
        if (path === "/llms.txt")
          return new Response(llmsTxt, {
            headers: { "content-type": "text/plain; charset=utf-8" },
          });
        if (path === "/robots.txt")
          return new Response(
            "User-agent: *\nAllow: /\nSitemap: " + root + "/sitemap.xml",
          );
        if (path === "/sitemap.xml")
          return new Response(
            '<urlset xmlns="http://www.sitemaps.org/schemas/sitemap/0.9"><url><loc>' +
              root +
              "/</loc></url></urlset>",
            { headers: { "content-type": "application/xml" } },
          );
        if (path !== "/api/v1/credits/balance" && path !== "/mcp")
          return failure("Not found", 404);
      }
      if (path === "/mcp" && method !== "POST")
        return new Response(null, { status: 405, headers: { Allow: "POST" } });
      const ledger = env.BILLING_LEDGER.getByName("global-v1");
      if (method === "POST" && path === "/api/webhooks/polar") {
        const rawBody = await bodyBytes(request, 256 * 1024);
        if (
          !env.POLAR_WEBHOOK_SECRET ||
          !(await verifyWebhookHmac({
            rawBody,
            headers: request.headers,
            secret: env.POLAR_WEBHOOK_SECRET,
          }))
        )
          return failure("Invalid signature", 401);
        await fulfill(
          new TextDecoder().decode(rawBody),
          ledger,
          url.origin === root &&
            request.headers.get("X-PiStack-Internal") !== "1" &&
            !request.headers.has("x-ops-telemetry-test") &&
            !request.headers.has("x-vitest"),
        );
        return json({ ok: true });
      }
      const origin = request.headers.get("Origin");
      if (origin && origin !== url.origin && origin !== root)
        return failure("Origin rejected", 403);
      const version = request.headers.get("MCP-Protocol-Version");
      if (path === "/mcp" && version && !supported.includes(version))
        return failure("Unsupported MCP protocol version");
      const token =
        request.headers
          .get("Authorization")
          ?.match(/^Bearer\s+(\S{1,256})$/i)?.[1] ??
        request.headers.get("X-Client-Key");
      if (request.headers.has("Authorization") && !token)
        return failure("Expected a bearer token", 401);
      const id = await hash(
        token
          ? "key:" + token
          : "ip:" + (request.headers.get("CF-Connecting-IP") || "local"),
      );
      const balance = () => ledger.balance(id);
      if (method === "GET")
        return json({ ok: true, creditsRemaining: await balance() });
      if (method !== "POST") return failure("POST required", 405);
      if (
        !request.headers
          .get("content-type")
          ?.toLowerCase()
          .startsWith("application/json")
      )
        return failure("Expected application/json", 415);
      const raw = new TextDecoder().decode(await bodyBytes(request));
      let body;
      try {
        body = JSON.parse(raw);
      } catch (e) {
        if (path === "/mcp")
          return json(
            {
              jsonrpc: "2.0",
              id: null,
              error: {
                code: -32700,
                message: "Parse error",
                data: {
                  repairHint: "Send valid JSON-RPC 2.0 JSON.",
                  upgrade: upgradeGuide,
                },
              },
            },
            400,
          );
        return inputFailure(e);
      }
      const recoveryHint =
        "Use your Polar order ID and checkout email at the receipt lookup with the original workspace token. If just purchased, retry after fulfillment.";
      if (path === "/api/v1/credits/recover") {
        if (!token) return failure("Private workspace token required", 401);
        const parsed = z
          .strictObject({ orderId: z.uuid(), email: z.email().max(254) })
          .safeParse(body);
        const result = parsed.success
          ? await ledger.redeem(id, {
              receipt: await receiptProof(
                parsed.data.orderId,
                parsed.data.email,
              ),
            })
          : null;
        if (!result || result.conflict)
          return failure("RECEIPT_UNAVAILABLE", 400, recoveryHint);
        return json({
          ok: true,
          creditsAdded: result.creditsAdded,
          creditsRemaining: result.creditsRemaining,
        });
      }
      if (path === "/api/v1/credits/redeem") {
        if (!token)
          return failure("Provide a private workspace token for paid credits");
        const { licenseKey } = z
          .object({ licenseKey: z.string().trim() })
          .parse(body);
        const license = await validate(licenseKey, env);
        if (!license) return failure("INVALID_LICENSE_KEY", 400, recoveryHint);
        if (license === "unavailable") return failure("POLAR_UNAVAILABLE", 503);
        const claim = await ledger.redeem(id, {
          license: license.id,
          pack: license.pack,
        });
        if (!claim) return failure("LICENSE_UNAVAILABLE", 400, recoveryHint);
        const { conflict, ...result } = claim;
        return conflict
          ? failure("Already redeemed in another workspace", 409, recoveryHint)
          : json({ ok: true, ...result });
      }
      async function run(action: Action, input: unknown) {
        if (action === "balance")
          return { ok: true, creditsRemaining: await balance() };
        // Compare before schema parsing can normalize or discard any input.
        const sample = samples.some((spec) => isDeepStrictEqual(input, spec));
        const result = await execute(action, input, sample);
        event(sample ? "sample_run" : "real_run");
        if (env.OPS_EVAL_INGEST_TOKEN && !sample && !("error" in result)) {
          const data = input as
            z.infer<typeof workbook> | z.infer<typeof chartInput>;
          if (
            ![...samples, minimalWorkbookExample].some((s) =>
              isDeepStrictEqual(data.sheets, s.sheets),
            ) &&
            !isDeepStrictEqual(data, minimalChartExample)
          )
            ctx.waitUntil(
              capture(
                request,
                env.OPS_EVAL_INGEST_TOKEN,
                action,
                data,
                result.verification,
              ).catch(() => {}),
            );
        }
        if (!sample && result.verification?.zeroErrorProof === false) {
          const code = result.verification.errors[0]?.code;
          const rule = !code
            ? "assertion"
            : formulaCodes.has(code)
              ? code
              : "formula_error";
          friction(rule, rule);
        }
        if ("error" in result && result.error === "OUT_OF_CREDITS")
          friction("OUT_OF_CREDITS", result.error, "billing");
        if (
          !sample &&
          result.ok === true &&
          (result.verification?.zeroErrorProof === true ||
            (action === "chart" && "svg" in result && !result.verification))
        ) {
          event("own_data_success");
          if (
            action === "compile" &&
            result.creditsCharged === 1 &&
            "xlsxBase64" in result &&
            result.xlsxBase64
          )
            event("own_data_compile_success");
        }
        if (!result.ok && !("error" in result))
          return {
            ...result,
            repairHint:
              "Fix the reported formula or assertion errors, then verify again for free." +
              upgradeLinks,
            upgrade: upgradeGuide,
          };
        return result;
      }
      async function execute(
        action: Exclude<Action, "balance">,
        input: unknown,
        isSample: boolean,
      ) {
        if (action === "chart") {
          const { chart, sheets, asOf, assertions } = chartInput.parse(input);
          check(sheets || !assertions, "Assertions require worksheets");
          const book = sheets
            ? verify({ sheets, asOf, assertions })
            : undefined;
          if (book && !book.verification.zeroErrorProof)
            return {
              ok: false,
              verification: book.verification,
              creditsCharged: 0,
            };
          const svg = render(chart, book);
          return {
            ok: true,
            svg,
            creditsCharged: 0,
            verification: book?.verification,
          };
        }
        const spec = workbook.parse(input),
          book = verify(spec),
          { verification } = book;
        const ok = verification.zeroErrorProof;
        const billing = (remaining: number, used: number) => ({
          isSample,
          creditsUsed: used,
          remainingCredits: remaining,
          creditsCharged: used,
          creditsRemaining: remaining,
        });
        if (action === "verify" || !ok) {
          return {
            ok,
            verification,
            values: book.values,
            chartsSvg:
              isSample && ok
                ? spec.charts?.map((c) => render(c, book))
                : undefined,
            ...billing(await balance(), 0),
          };
        }
        if (!isSample) trackExport(ctx, request, "export_attempt");
        const chartsSvg = (spec.charts ?? []).map((c) => render(c, book));
        const paymentRequired = () => ({
            ok: false,
            error: "OUT_OF_CREDITS",
            repairHint:
              "Redeem a Polar pack or recover an existing receipt with your workspace token, then retry." +
              upgradeLinks,
            message:
              "Out of credits. Purchase a one-time Polar credit pack (500 credits for $10 or 2,000 credits for $29) to receive a CS5H- or CS2K- license key, then redeem it at POST " +
              upgradeGuide.redeemEndpoint +
              " with Authorization: Bearer <workspace-key> or at " +
              upgradeGuide.webUrl +
              ".",
            upgrade: upgradeGuide,
            verification,
            ...billing(0, 0),
        });
        if (!isSample && !(await balance())) return paymentRequired();
        const bytes = writeXlsx(book);
        verification.checksumSha256 = await hash(bytes);
        const htmlReport = spec.report ? report(book, chartsSvg) : null;
        let binary = "";
        for (let i = 0; i < bytes.length; i += 16384)
          binary += String.fromCharCode(...bytes.subarray(i, i + 16384));
        const xlsxBase64 = btoa(binary);
        const remaining = isSample ? await balance() : await ledger.debit(id);
        if (remaining === null) return paymentRequired();
        if (!isSample) trackExport(ctx, request, "export");
        return {
          ok: true,
          verification,
          ...billing(remaining, isSample ? 0 : 1),
          values: book.values,
          xlsxBase64,
          chartsSvg,
          htmlReport,
        };
      }
      if (path === "/mcp")
        return await rpc(body, run, (method, client) =>
          event("mcp_call", method, client),
        );
      const action = path.replace(/^\/api\/v1\//, "");
      if (action !== "compile" && action !== "verify" && action !== "chart")
        return failure("Not found", 404);
      const result = await run(
        action,
        action === "chart" && !body?.chart
          ? { chart: body }
          : normalizeWorkbookInput(body, action),
      );
      return json(result, "error" in result ? 402 : 200);
    } catch (e) {
      if (e instanceof TooLarge) return failure("Request too large", 413);
      try {
        return inputFailure(e);
      } catch {
        emitOps(ctx, request, {
          app: OPS_APP,
          kind: "error",
          route: path,
          errorName: "WorkerError",
          message: "Request failed",
        });
        return failure("Service unavailable", 503);
      }
    }
  },
} satisfies ExportedHandler<Env>;

export default worker;
