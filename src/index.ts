export { BillingLedgerDO } from "./billing/ledger-do";
import { validate, packs, publicPacks, organization_id } from "./billing/polar";
import { verifyWebhookHmac } from "./billing/webhooks";
import { emitOps, OPS_APP, type OpsEventPayload } from "./opsTelemetry";
import { verify } from "./engine/evaluator";
import { check, workbook } from "./engine/spec";
import { render, report } from "./engine/chartRenderer";
import { hash, writeXlsx } from "./engine/xlsxWriter";
import {
  rpc,
  supported,
  manifest,
  serverCard,
  badInput,
  inputRule,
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

const formulaCodes = new Set([
  "#DIV/0!",
  "#N/A",
  "#NAME?",
  "#NUM!",
  "#REF!",
  "#VALUE!",
  "CS_CIRCULAR_REF",
]);
const samples = [revenue, close, broken];
const root = server.websiteUrl;
const mcpEndpoint = server.remotes[0].url;
const upgradeGuide = {
  webUrl: root + "/#credits",
  redeemEndpoint: root + "/api/v1/credits/redeem",
  packs: publicPacks,
};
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
    redeem: root + "/api/v1/credits/redeem",
  },
  pricing: {
    freeCredits: 100,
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
  "- Redeem Polar license key: POST " + root + "/api/v1/credits/redeem",
  "",
  "## Pricing & Credits",
  "- Free tier: 100 free compile credits (no card required); formula verification, SVG charts, and built-in samples are always free.",
  ...publicPacks.map(
    (p) =>
      `- ${p.id}: ${p.credits} credits for $${p.priceUsd} — ${p.checkoutUrl}`,
  ),
  "- Redeem license keys via POST " +
    root +
    "/api/v1/credits/redeem with Authorization: Bearer <workspace-key> or at " +
    root +
    "/#credits.",
].join("\n");
const json = (data: unknown, status = 200) =>
  Response.json(data, { status, headers: { "Cache-Control": "no-store" } });
const failure = (error: string, status = 400) =>
  json({ ok: false, error, creditsCharged: 0 }, status);
async function bodyText(req: Request) {
  const decoder = new TextDecoder();
  let size = 0,
    text = "";
  if (req.body)
    for await (const b of req.body) {
      size += b.byteLength;
      check(size <= 512000, "Request exceeds 512 KB");
      text += decoder.decode(b, { stream: true });
    }
  return text + decoder.decode();
}
const worker = {
  async fetch(request, env, ctx): Promise<Response> {
    if (request.method === "HEAD") {
      const get = await worker.fetch(
        new Request(request, { method: "GET" }),
        env,
        ctx,
      );
      return new Response(null, get);
    }
    const url = new URL(request.url),
      path = url.pathname,
      method = request.method;
    const event = (
      stage: Extract<OpsEventPayload, { kind: "funnel" }>["stage"],
    ) =>
      emitOps(ctx, request, {
        app: OPS_APP,
        kind: "funnel",
        stage,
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
        friction(path + "::input_error", inputRule(e));
      return failure(message);
    };
    try {
      if (method === "GET") {
        if (path === "/") {
          const page = await env.ASSETS.fetch(new URL("/index.html", url));
          const res = new Response(page.body, page);
          res.headers.set(
            "Content-Security-Policy",
            "default-src 'self'; script-src 'self' https://ops.pistacks.com https://static.cloudflareinsights.com; connect-src 'self' https://ops.pistacks.com https://cloudflareinsights.com; img-src 'self' blob:; object-src 'none'; frame-ancestors 'none'; base-uri 'none'",
          );
          // Local previews must not send pageviews to the production beacon.
          if (["localhost", "127.0.0.1", "[::1]"].includes(url.hostname))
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
      const origin = request.headers.get("Origin");
      if (origin && origin !== url.origin && origin !== root)
        return failure("Origin rejected", 403);
      const version = request.headers.get("MCP-Protocol-Version");
      if (path === "/mcp" && version && !supported.includes(version))
        return failure("Unsupported MCP protocol version");
      const ledger = env.BILLING_LEDGER.getByName("global-v1");
      if (method === "POST" && path === "/api/webhooks/polar") {
        const rawBody = await bodyText(request);
        if (
          !env.POLAR_WEBHOOK_SECRET ||
          !(await verifyWebhookHmac({
            rawBody,
            headers: request.headers,
            secret: env.POLAR_WEBHOOK_SECRET,
            directHeaderName: "x-polar-signature",
          }))
        )
          return failure("Invalid signature", 401);
        const { type, data } = JSON.parse(rawBody);
        const productId = data?.product_id ?? data?.product?.id;
        if (
          type === "order.paid" &&
          data?.id &&
          Object.values(packs).some((p) => p.product === productId) &&
          (!data.organization_id || data.organization_id === organization_id) &&
          (await ledger.recordOrder(data.id))
        )
          event("checkout_paid");
        return json({ ok: true });
      }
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
      const raw = await bodyText(request);
      let body;
      try {
        body = JSON.parse(raw);
      } catch (e) {
        if (path === "/mcp")
          return json(
            {
              jsonrpc: "2.0",
              id: null,
              error: { code: -32700, message: "Parse error" },
            },
            400,
          );
        return inputFailure(e);
      }
      if (path === "/api/v1/credits/redeem") {
        if (!token)
          return failure("Provide a private workspace token for paid credits");
        const { licenseKey } = z
          .object({ licenseKey: z.string().trim() })
          .parse(body);
        const license = await validate(licenseKey, env);
        if (!license) return failure("INVALID_LICENSE_KEY");
        if (license === "unavailable") return failure("POLAR_UNAVAILABLE", 503);
        const { conflict, ...result } = await ledger.redeem(
          id,
          license.id,
          license.amount,
        );
        return conflict
          ? failure("Already redeemed in another workspace", 409)
          : json({ ok: true, ...result });
      }
      async function run(action: Action, input: unknown) {
        if (action === "balance")
          return { ok: true, creditsRemaining: await balance() };
        // Compare before schema parsing can normalize or discard any input.
        const sample = samples.some((spec) => isDeepStrictEqual(input, spec));
        event(sample ? "sample_run" : "real_run");
        const result = await execute(action, input, sample);
        if (!sample && result.verification?.zeroErrorProof === false) {
          const code = result.verification.errors[0]?.code;
          const rule = !code
            ? "assertion"
            : formulaCodes.has(code)
              ? code
              : "formula_error";
          friction(path + "::" + rule, rule);
        }
        if ("error" in result && result.error === "OUT_OF_CREDITS")
          friction(path + "::OUT_OF_CREDITS", result.error, "billing");
        if (
          !sample &&
          result.ok === true &&
          result.verification?.zeroErrorProof === true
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
        const chartsSvg = (spec.charts ?? []).map((c) => render(c, book));
        const bytes = writeXlsx(book);
        verification.checksumSha256 = await hash(bytes);
        const htmlReport = spec.report ? report(book, chartsSvg) : null;
        let binary = "";
        for (let i = 0; i < bytes.length; i += 16384)
          binary += String.fromCharCode(...bytes.subarray(i, i + 16384));
        const xlsxBase64 = btoa(binary);
        const remaining = isSample ? await balance() : await ledger.debit(id);
        if (remaining === null)
          return {
            ok: false,
            error: "OUT_OF_CREDITS",
            message:
              "Out of credits. Purchase a Polar credit pack (500 credits for $10 or 2,000 credits for $29) to receive a CS5H- or CS2K- license key, then redeem it at POST " +
              upgradeGuide.redeemEndpoint +
              " with Authorization: Bearer <workspace-key> or at " +
              upgradeGuide.webUrl +
              ".",
            upgrade: upgradeGuide,
            verification,
            ...billing(0, 0),
          };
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
        return await rpc(
          body,
          (action, input) => {
            event("mcp_call");
            return run(action, input);
          },
          friction,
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
