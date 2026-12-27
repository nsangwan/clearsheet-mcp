import { afterEach, expect, it, vi } from "vitest";
import { env, exports } from "cloudflare:workers";
import {
  createExecutionContext,
  runInDurableObject,
  runDurableObjectAlarm,
  waitOnExecutionContext,
} from "cloudflare:test";
import { hash } from "../src/engine/xlsxWriter";
import worker from "../src/index";
import { organization_id, packs } from "../src/billing/polar";
import broken from "../public/broken-formula.json";
import sample from "../public/sample.json";
afterEach(async () => {
  vi.restoreAllMocks();
  // The global ledger survives between tests. Never leave a live Ops alarm behind.
  await runInDurableObject(
    env.BILLING_LEDGER.getByName("global-v1"),
    async (_, state) => {
      await state.storage.deleteAlarm();
      state.storage.sql.exec("DELETE FROM pending_paid; DELETE FROM clicks");
    },
  );
});
const origin = "https://clearsheet.example";
async function request(
  path: string,
  data?: unknown,
  key: string = crypto.randomUUID(),
  headers: Record<string, string> = {},
) {
  const ctx = createExecutionContext();
  const r = await worker.fetch(
    new Request(origin + path, {
      method: data === undefined ? "GET" : "POST",
      headers: {
        "content-type": "application/json",
        Authorization: "Bearer " + key,
        ...headers,
      },
      body: JSON.stringify(data),
    }),
    env,
    ctx,
  );
  await waitOnExecutionContext(ctx);
  return { status: r.status, ...(await r.json<any>()) };
}
async function fund(key: string) {
  const ledger = env.BILLING_LEDGER.getByName("global-v1");
  const receipt = crypto.randomUUID();
  await ledger.paid(crypto.randomUUID(), "CS5H", receipt);
  await ledger.redeem(await hash("key:" + key), { receipt });
}
const post = (action: string, data?: unknown, key?: string) =>
  request("/api/v1/" + action, data, key);
it.each([
  ["IF(TRUE,42,UNKNOWN(1))", "#NAME?"],
  ['"', "#VALUE!"],
  ["1/0", "#DIV/0!"],
  ["Missing!A1", "#REF!"],
  ["XFE1", "#REF!"],
  ["A1048577", "#REF!"],
  ["#REF!", "#REF!"],
  ["UNSUPPORTED(4)", "#NAME?"],
  ["badname", "#NAME?"],
  ['"bad"+1', "#VALUE!"],
  ["VLOOKUP(123,B1:C2,2,FALSE)", "#N/A"],
  ["10^999", "#NUM!"],
  ["A1+1", "CS_CIRCULAR_REF"],
])("rejects %s with no charge", async (formula, code) => {
  const key = crypto.randomUUID();
  const r = await post(
    "compile",
    { sheets: [{ name: "Test", cells: { A1: { formula } } }] },
    key,
  );
  expect(r).toMatchObject({
    ok: false,
    verification: {
      zeroErrorProof: false,
      errors: [{ code, formula, cell: "Test!A1" }],
    },
    creditsCharged: 0,
    creditsRemaining: 0,
  });
  expect(r.xlsxBase64).toBeUndefined();
  expect((await post("credits/balance", undefined, key)).creditsRemaining).toBe(
    0,
  );
});
it("blocks billing on failed assertions", async () => {
  const r = await post("compile", {
    ...sample,
    assertions: [
      { label: "wrong", cell: "Revenue!B2", equals: 20 },
      { label: "false", formula: "1=2" },
    ],
  });
  expect(r).toMatchObject({
    verification: {
      zeroErrorProof: false,
      assertions: [{ passed: false }, { passed: false }],
    },
    creditsCharged: 0,
  });
});
it("compiles Revenue for free, returns independently hashed bytes and printable report", async () => {
  const key = crypto.randomUUID();
  const v = await post("verify", sample, key);
  expect(v).toMatchObject({
    ok: true,
    creditsCharged: 0,
    creditsRemaining: 0,
    values: { "Revenue!D6": 103000 },
  });
  expect(v.xlsxBase64).toBeUndefined();
  const result = await post("compile", sample, key);
  expect(result).toMatchObject({
    ok: true,
    isSample: true,
    creditsUsed: 0,
    remainingCredits: 0,
    creditsCharged: 0,
    creditsRemaining: 0,
    verification: { zeroErrorProof: true, formulaCount: 7 },
  });
  const bytes = Uint8Array.from(atob(result.xlsxBase64), (c) =>
    c.charCodeAt(0),
  );
  const digest = await crypto.subtle.digest("SHA-256", bytes);
  expect(result.verification.checksumSha256).toBe(
    Buffer.from(digest).toString("hex"),
  );
  expect(result.htmlReport).toContain(result.chartsSvg[0]);
  expect(result.htmlReport).toContain("Verified");
  expect((await post("credits/balance", undefined, key)).creditsRemaining).toBe(
    0,
  );
});
it.each([
  [
    "one edited Revenue cell",
    {
      ...sample,
      sheets: [
        {
          ...sample.sheets[0],
          rows: sample.sheets[0].rows.map((row, i) =>
            i === 1 ? ["Q1", 42001, ...row.slice(2)] : row,
          ),
        },
      ],
    },
    {},
  ],
  [
    "a custom workbook with a spoofed sample header",
    { sheets: [{ name: "Custom", rows: [[123]] }] },
    { "X-ClearSheet-Sample": "1" },
  ],
] as const)("charges for %s", async (_, data, headers) => {
  const key = crypto.randomUUID();
  expect(await post("credits/balance", undefined, key)).toMatchObject({
    creditsRemaining: 0,
  });
  await fund(key);
  expect(await request("/api/v1/compile", data, key, headers)).toMatchObject({
    ok: true,
    isSample: false,
    creditsUsed: 1,
    creditsCharged: 1,
    remainingCredits: 499,
    creditsRemaining: 499,
  });
  expect(await post("credits/balance", undefined, key)).toMatchObject({
    creditsRemaining: 499,
  });
});
it("serializes concurrent debits without overdrawing", async () => {
  const ledger = env.BILLING_LEDGER.getByName("race");
  await ledger.paid("race", "CS5H", "proof");
  await ledger.redeem("test", { receipt: "proof" });
  const results = await Promise.all(
    Array.from({ length: 502 }, () => ledger.debit("test")),
  );
  expect(results.filter((r) => r === null)).toHaveLength(2);
  expect(await ledger.balance("test")).toBe(0);
});
it("checks input and chart ranges before charging", async () => {
  const key = crypto.randomUUID();
  for (const data of [
    { sheets: [] },
    { ...sample, charts: [{ type: "bar", range: "Missing!A1:B3" }] },
    { sheets: [{ name: "Test", cells: { A1: "=SUM(B1:B1000000)" } }] },
  ]) {
    expect(await post("compile", data, key)).toMatchObject({
      status: 400,
      creditsCharged: 0,
    });
  }
  expect((await post("credits/balance", undefined, key)).creditsRemaining).toBe(
    0,
  );
});
it("serves explicit and verified chart data", async () => {
  expect(
    (
      await post("chart", {
        type: "bar",
        labels: ["A"],
        series: [{ name: "Units", values: [99] }],
      })
    ).svg,
  ).toContain("Units");
  expect(
    (await post("chart", { chart: sample.charts[0], sheets: sample.sheets }))
      .svg,
  ).toContain("76,000");
});
it.each(["CS5H", "CS2K"] as const)(
  "credits %s once across concurrent replays and workspaces",
  async (prefix) => {
    const pack = packs[prefix],
      key = crypto.randomUUID(),
      licenseKey = prefix + "-test";
    const purchase = order(pack.product);
    const license = crypto.randomUUID();
    await hook("benefit_grant.created", grant(purchase.id, license));
    await hook("order.paid", purchase);
    const fetch = vi.spyOn(globalThis, "fetch").mockImplementation(async () =>
      Response.json({
        id: license,
        status: "granted",
        organization_id,
        product_id: pack.product,
      }),
    );
    const claim = () => post("credits/redeem", { licenseKey }, key);
    const results = await Promise.all([claim(), claim()]);
    expect(results.map((r) => r.creditsAdded).sort()).toEqual([
      0,
      pack.credits,
    ]);
    expect(fetch.mock.calls[0][0]).toBe(
      "https://api.polar.sh/v1/customer-portal/license-keys/validate",
    );
    expect(
      new Headers(fetch.mock.calls[0][1]?.headers).get("Polar-Version"),
    ).toBe("2026-10");
    expect(JSON.parse(String(fetch.mock.calls[0][1]?.body))).toEqual({
      key: licenseKey,
      organization_id,
    });
    expect((await claim()).creditsRemaining).toBe(pack.credits);
    expect((await post("credits/redeem", { licenseKey })).status).toBe(409);
  },
);
it.each([
  { status: "revoked" },
  { status: "granted", organization_id: "other" },
  { status: "granted", product_id: "wrong" },
  { status: "granted", expires_at: "2000-01-01" },
])("rejects invalid Polar response %j", async (data) => {
  vi.spyOn(globalThis, "fetch").mockResolvedValue(Response.json({id:crypto.randomUUID(),...data}));
  expect(
    await post("credits/redeem", { licenseKey: "CS5H-invalid" }),
  ).toMatchObject({ status: 400, error: "INVALID_LICENSE_KEY" });
});
it("rejects unsigned webhooks", async () => {
  expect((await request("/api/webhooks/polar", {})).status).toBe(401);
});
it("leaves landing page telemetry to the browser under a restricted CSP", async () => {
  const spy = vi.spyOn(globalThis, "fetch").mockResolvedValue(new Response());
  const ctx = createExecutionContext();
  const response = await worker.fetch(
    new Request(origin + "/", { headers: { "x-ops-telemetry-test": "1" } }),
    env,
    ctx,
  );
  await waitOnExecutionContext(ctx);
  expect(spy).not.toHaveBeenCalled();
  expect(response.status).toBe(200);
  const csp = response.headers.get("Content-Security-Policy");
  expect(csp).toContain("script-src 'self' https://ops.pistacks.com");
  expect(csp).toContain("connect-src 'self' https://ops.pistacks.com");
  expect(csp).toMatch(
    /script-src [^;]*https:\/\/static\.cloudflareinsights\.com/,
  );
  expect(csp).toMatch(/connect-src [^;]*https:\/\/cloudflareinsights\.com/);
  expect(csp).not.toContain("unsafe-inline");
});

it("links each credit pack to its tracking context and lists agent integrations", async () => {
  const response = await exports.default.fetch(origin + "/");
  const skill = "https://clawhub.ai/nsangwan/skills/clearsheet-mcp";
  const selectors = [
    ".hero button#sample",
    "#editor button#month-end",
    "#editor button#broken-formula",
    'head script[defer][src="https://ops.pistacks.com/beacon.js"][data-app="clearsheet-mcp"]',
    `#connect a[href="${skill}"]`,
    `footer a[href="${skill}"]`,
    'footer a[href="https://glama.ai/mcp/connectors/io.github.nsangwan/clearsheet-mcp"]',
    'footer a[href="https://registry.modelcontextprotocol.io/v0.1/servers/io.github.nsangwan%2Fclearsheet-mcp/versions/latest"]',
    'footer a[href="https://hub.pistacks.com"]',
  ];
  for (const id of Object.keys(packs)) {
    selectors.push(
      `#credits a[href="/checkout/${id}"][target="_blank"][rel="noopener"][referrerpolicy="origin"]`,
    );
  }
  expect(await response.clone().text()).not.toMatch(/data-ops-upgrade|upgrade_click|buy\.polar\.sh/);
  const missing = new Set(selectors);
  const html = new HTMLRewriter();
  for (const selector of selectors) {
    html.on(selector, {
      element() {
        missing.delete(selector);
      },
    });
  }
  expect(await html.transform(response).text()).toContain(
    "npx clawhub install nsangwan/clearsheet-mcp",
  );
  expect([...missing]).toEqual([]);
});

it("reconciles the close and compiles a chart without counting real activity", async () => {
  const close = await (
    await exports.default.fetch(origin + "/month-end.json")
  ).json();
  const spy = vi.spyOn(globalThis, "fetch").mockResolvedValue(new Response());
  const key = crypto.randomUUID();
  const run = (action: string) =>
    request("/api/v1/" + action, close, key, {
      "X-ClearSheet-Sample": "1",
      "x-ops-telemetry-test": "1",
      "X-PiStack-Internal": "1",
    });
  expect(await run("verify")).toMatchObject({
    ok: true,
    creditsCharged: 0,
    creditsRemaining: 0,
    verification: { formulaCount: 23, zeroErrorProof: true },
    values: { "Summary!C5": 112500, "Summary!D6": 7220, "Summary!E2": 0.05 },
  });
  const compiled = await run("compile");
  expect(compiled).toMatchObject({
    ok: true,
    isSample: true,
    creditsUsed: 0,
    remainingCredits: 0,
    creditsCharged: 0,
    creditsRemaining: 0,
  });
  expect(await post("credits/balance", undefined, key)).toMatchObject({
    creditsRemaining: 0,
  });
  expect(atob(compiled.xlsxBase64).startsWith("PK")).toBe(true);
  expect(compiled.chartsSvg[0]).toContain("November close");
  expect(
    spy.mock.calls.map(([, init]) => JSON.parse(String(init?.body)).stage),
  ).toEqual(["sample_run", "sample_run"]);
});

it("rejects the zero budget on verify and compile without a ledger debit", async () => {
  const broken = await (
    await exports.default.fetch(origin + "/broken-formula.json")
  ).json();
  const key = crypto.randomUUID();
  const balance = async () =>
    (await post("credits/balance", undefined, key)).creditsRemaining;
  const before = await balance();
  for (const action of ["verify", "compile"]) {
    const result = await request("/api/v1/" + action, broken, key, {
      "X-ClearSheet-Sample": "1",
    });
    expect(result).toMatchObject({
      status: 200,
      ok: false,
      creditsCharged: 0,
      creditsRemaining: before,
      isSample: true,
      creditsUsed: 0,
      verification: {
        zeroErrorProof: false,
        errors: [{ cell: "Departments!D2", code: "#DIV/0!" }],
      },
    });
    expect(result.xlsxBase64).toBeUndefined();
    expect(await balance()).toBe(before);
  }
});

it("separates sample, failed real and successful real events and forwards internal header", async () => {
  const spy = vi.spyOn(globalThis, "fetch").mockResolvedValue(new Response());
  const run = (data: unknown, sample = false) =>
    request("/api/v1/verify", data, "test", {
      "X-PiStack-Internal": "1",
      "x-ops-telemetry-test": "1",
      "X-ClearSheet-Sample": sample ? "1" : "0",
    });
  await run(sample, true);
  await run({ sheets: [{ name: "S", cells: { A1: "=1/0" } }] });
  await run({ sheets: [{ name: "S", cells: { A1: 20 } }] });
  expect(
    spy.mock.calls.map(([url, init]) => {
      expect(url).toBe("https://ops.pistacks.com/v1/ingest");
      expect(new Headers(init?.headers).get("X-PiStack-Internal")).toBe("1");
      const event = JSON.parse(String(init?.body));
      return event.stage ?? event.rule;
    }),
  ).toEqual([
    "sample_run",
    "real_run",
    "#DIV/0!",
    "real_run",
    "own_data_success",
  ]);
});
it("supports MCP initialization, tool discovery and all calls over HTTP", async () => {
  const key = crypto.randomUUID();
  const rpc = (method: string, params = {}) =>
    request("/mcp", { jsonrpc: "2.0", id: 1, method, params }, key);
  expect(
    (await rpc("initialize", { protocolVersion: "2025-06-18" })).result
      .protocolVersion,
  ).toBe("2025-06-18");
  const list = (await rpc("tools/list")).result.tools;
  expect(list.map((tool: { name: string }) => tool.name)).toEqual(
    expect.arrayContaining([
      "compile_verified_xlsx",
      "verify_spreadsheet_formulas",
      "verify_workbook_spec",
      "render_verified_svg_chart",
      "check_credit_balance",
    ]),
  );
  for (const t of list) {
    expect(t.annotations.readOnlyHint).toBe(!t.name.startsWith("compile"));
    const args = t.name.startsWith("check")
      ? {}
      : t.name.startsWith("render")
        ? { chart: sample.charts[0], sheets: sample.sheets }
        : sample;
    const r = await rpc("tools/call", { name: t.name, arguments: args });
    expect(JSON.parse(r.result.content[0].text).ok).toBe(true);
  }
  expect((await rpc("tools/call", { name: "invalid" })).error.code).toBe(
    -32602,
  );
});
it("verifies the Cline installation example for free", async () => {
  const { result } = await request(
    "/mcp",
    toolCall("verify_workbook_spec", {
      sheets: [{ name: "Sample", rows: [[2], ["=A1*3"]] }],
    }),
  );
  expect(result.isError).toBe(false);
  expect(JSON.parse(result.content[0].text)).toMatchObject({
    ok: true,
    verification: { zeroErrorProof: true, formulaCount: 1 },
    values: { "Sample!A2": 6 },
    creditsCharged: 0,
  });
});

it("serves a 400×400 PNG for the Cline marketplace", async () => {
  const response = await exports.default.fetch(origin + "/icon-400.png");
  expect(response.status).toBe(200);
  expect(response.headers.get("content-type")).toBe("image/png");
  const bytes = await response.arrayBuffer();
  expect(bytes.byteLength).toBeLessThan(50_000);
  expect([...new Uint8Array(bytes, 0, 8)]).toEqual([
    137, 80, 78, 71, 13, 10, 26, 10,
  ]);
  const view = new DataView(bytes);
  expect(view.getUint32(8)).toBe(13);
  expect(new TextDecoder().decode(bytes.slice(12, 16))).toBe("IHDR");
  expect(view.getUint32(16)).toBe(400);
  expect(view.getUint32(20)).toBe(400);
});

it("serves discovery routes and accepts notifications without response bodies", async () => {
  for (const path of [
    "/",
    "/health",
    "/icon.svg",
    "/robots.txt",
    "/sitemap.xml",
    "/server.json",
    "/.well-known/mcp.json",
    "/.well-known/mcp/server-card.json",
    "/llms.txt",
    "/api/v1/config",
  ])
    expect((await exports.default.fetch(origin + path)).status, path).toBe(200);
  const r = await exports.default.fetch(origin + "/mcp", {
    method: "POST",
    headers: { "content-type": "application/json" },
    body: JSON.stringify({
      jsonrpc: "2.0",
      method: "notifications/initialized",
    }),
  });
  expect(r.status).toBe(202);
});

it("does not grant credits by rotating IP addresses", async () => {
  const run = (ip: string) =>
    exports.default
      .fetch(origin + "/api/v1/compile", {
        method: "POST",
        headers: { "content-type": "application/json", "CF-Connecting-IP": ip },
        body: JSON.stringify({ sheets: [{ name: "S", rows: [[2]] }] }),
      })
      .then((r) => r.json<{ creditsRemaining: number }>());
  expect((await run("192.0.2.10")).creditsRemaining).toBe(0);
  expect((await run("192.0.2.10")).creditsRemaining).toBe(0);
  expect((await run("192.0.2.11")).creditsRemaining).toBe(0);
});
it("returns 402 without artifacts at exhaustion and allows free verification", async () => {
  const key = crypto.randomUUID();
  const spy = vi.spyOn(globalThis, "fetch").mockResolvedValue(new Response());
  const headers = { "x-ops-telemetry-test": "1" };
  const custom = { ...sample, report: false };
  const r = await request("/api/v1/compile", custom, key, headers);
  const mcp = await request(
    "/mcp",
    toolCall("compile_verified_xlsx", custom),
    key,
    headers,
  );
  expect(mcp.status).toBe(402);
  const mcpBody = JSON.parse(mcp.result.content[0].text);
  expect(mcpBody).toMatchObject({
    error: "OUT_OF_CREDITS",
    creditsCharged: 0,
    upgrade: {
      webUrl: "https://clearsheet.pistacks.com/#credits",
      redeemEndpoint: "https://clearsheet.pistacks.com/api/v1/credits/redeem",
      packs: [
        {
          id: "CS5H",
          credits: 500,
          priceUsd: 10,
          checkoutUrl: packs.CS5H.checkoutUrl,
        },
        {
          id: "CS2K",
          credits: 2000,
          priceUsd: 29,
          checkoutUrl: packs.CS2K.checkoutUrl,
        },
      ],
    },
  });
  expect(r.repairHint).toContain("recover");
  for (const link of [
    packs.CS5H.checkoutUrl,
    packs.CS2K.checkoutUrl,
    mcpBody.upgrade.wiseB2bUrl,
  ]) {
    expect(r.repairHint).toContain(link);
    expect(mcpBody.repairHint).toContain(link);
  }
  expect(mcpBody.upgrade).toMatchObject({
    defaultPack: "CS5H",
    wiseB2bUrl: expect.stringContaining("Wise"),
    receiptLookup: "https://clearsheet.pistacks.com/api/v1/credits/recover",
  });
  expect(r.upgrade).toEqual(mcpBody.upgrade);
  expect(mcp.result._meta.upgrade).toEqual(r.upgrade);
  expect(mcpBody.message).toContain("/api/v1/credits/redeem");
  expect(
    spy.mock.calls.map(([, init]) => {
      const event = JSON.parse(String(init?.body));
      return event.stage ?? [event.kind, event.category, event.rule];
    }),
  ).toEqual([
    "real_run",
    ["friction", "billing", "OUT_OF_CREDITS"],
    "mcp_call",
    "real_run",
    ["friction", "billing", "OUT_OF_CREDITS"],
  ]);
  expect(r).toMatchObject({
    status: 402,
    creditsCharged: 0,
    creditsRemaining: 0,
    upgrade: {
      webUrl: "https://clearsheet.pistacks.com/#credits",
      redeemEndpoint: "https://clearsheet.pistacks.com/api/v1/credits/redeem",
    },
  });
  expect(r.upgrade.packs.map((p: { checkoutUrl: string }) => p.checkoutUrl)).toEqual([
    packs.CS5H.checkoutUrl,
    packs.CS2K.checkoutUrl,
  ]);
  expect(r.xlsxBase64).toBeUndefined();
  expect(await post("verify", sample, key)).toMatchObject({
    ok: true,
    creditsRemaining: 0,
  });
});
it("separates invalid Polar credentials from retryable service failures", async () => {
  const fetch = vi
    .spyOn(globalThis, "fetch")
    .mockResolvedValueOnce(new Response(null, { status: 404 }))
    .mockResolvedValueOnce(new Response(null, { status: 429 }));
  const send = () => post("credits/redeem", { licenseKey: "CS5H-test" });
  expect((await send()).status).toBe(400);
  expect((await send()).status).toBe(503);
  expect(fetch).toHaveBeenCalledTimes(2);
});
it("rejects cross-origin browser calls to MCP before executing tools", async () => {
  expect(
    (
      await request(
        "/mcp",
        { jsonrpc: "2.0", id: 2, method: "initialize" },
        "test",
        { Origin: "https://other.example" },
      )
    ).status,
  ).toBe(403);
});
it("provides recursive MCP parameter descriptions without introducing fake properties", async () => {
  const response = await exports.default.fetch(
    origin + "/.well-known/mcp.json",
  );
  const manifest = await response.json<{ tools: { inputSchema: object }[] }>();
  function visit(node: any) {
    if (!node || typeof node !== "object") return;
    for (const child of Object.values(node.properties ?? {}) as any[]) {
      expect(child.description).toBeTruthy();
      visit(child);
    }
    for (const child of node.anyOf ?? []) visit(child);
    if (node.items) visit(node.items);
    if (node.additionalProperties) visit(node.additionalProperties);
  }
  for (const tool of manifest.tools) visit(tool.inputSchema);
});
it("rejects unsupported MCP protocol versions", async () => {
  const r = await request(
    "/mcp",
    { jsonrpc: "2.0", id: 1, method: "ping" },
    "local",
    { "MCP-Protocol-Version": "unsupported" },
  );
  expect(r.status).toBe(400);
});

it("offers a hero sample link and a runnable anonymous compile alongside client setup", async () => {
  const html = await (await exports.default.fetch(origin + "/")).text();
  expect(html).not.toMatch(/workbench|deterministic|non-summing|socrata|strictly unbundled|evidence graph|discrepancy sheet|co-pilot/i);
  expect(html).toContain("Need a lower price? Tell us what's fair.");
  expect(html).toMatch(/checkout\/CS5H[^]*?<\/a\s*>\s*<details class="price-feedback">/);
  const hero = html.split('<section class="hero">')[1].split("</section>")[0];
  expect(hero).toContain('href="#editor"');
  expect(hero).toContain("Each custom download costs one credit");
  expect(hero.replace(/\s+/g, " ")).toContain(
    "Samples and formula checks are free.",
  );
  expect(hero).toContain("$10 for 500 credits or $29 for 2,000");
  const setup = html.split('id="connect"')[1].split("</section>")[0];
  for (const text of [
    "Cursor",
    ".cursor/mcp.json",
    "Claude Code",
    "Claude Desktop",
    "Settings → Connectors → Add custom connector",
    "OpenClaw",
    "npx clawhub install nsangwan/clearsheet-mcp",
  ])
    expect(setup).toContain(text);
  const snippets = Array.from(
    setup.matchAll(/<pre(?:\s+[^>]*)?>([^<]+)<\/pre>/g),
    (m) => m[1],
  );
  expect(JSON.parse(snippets[0]).mcpServers.clearsheet.url).toBe(
    "https://clearsheet.pistacks.com/mcp",
  );
  expect(snippets[1].trim()).toBe(
    "claude mcp add --transport http clearsheet https://clearsheet.pistacks.com/mcp",
  );
  expect(snippets[2]).toBe("https://clearsheet.pistacks.com/mcp");
  const [command, content, data] = snippets[3].split(/\\\n\s*/);
  expect(command.trim()).toBe(
    "curl -fsS https://clearsheet.pistacks.com/sample.json | curl -sS -X POST https://clearsheet.pistacks.com/api/v1/compile",
  );
  expect(content.trim()).toBe("-H 'Content-Type: application/json'");
  expect(data.trim()).toBe("--data-binary @-");
  const body = await (
    await exports.default.fetch(origin + "/sample.json")
  ).text();
  const spy = vi.spyOn(globalThis, "fetch").mockResolvedValue(new Response());
  const ctx = createExecutionContext();
  const response = await worker.fetch(
    new Request(origin + "/api/v1/compile", {
      method: "POST",
      body,
      headers: {
        "Content-Type": "application/json",
        "x-ops-telemetry-test": "1",
      },
    }),
    env,
    ctx,
  );
  await waitOnExecutionContext(ctx);
  expect(await response.json()).toMatchObject({
    ok: true,
    isSample: true,
    creditsUsed: 0,
    verification: { zeroErrorProof: true, formulaCount: 7 },
  });
  expect(
    spy.mock.calls.map(([, init]) => JSON.parse(String(init?.body)).stage),
  ).toEqual(["sample_run"]);
});

function toolCall(name: string, input: unknown) {
  return {
    jsonrpc: "2.0",
    id: 1,
    method: "tools/call",
    params: { name, arguments: input },
  };
}

it.each(["REST", "MCP"])(
  "isolates charged compile telemetry over %s",
  async (transport) => {
    const spy = vi.spyOn(globalThis, "fetch").mockResolvedValue(new Response());
    const key = crypto.randomUUID();
    await fund(key);
    const book = {
      sheets: [{ name: "PrivateSheet", rows: [[73491, "=A1*2"]] }],
    };
    const tools = {
      compile: "compile_verified_xlsx",
      verify: "verify_spreadsheet_formulas",
      chart: "render_verified_svg_chart",
      "credits/balance": "check_credit_balance",
    };
    const mcp = transport === "MCP";
    async function checkEvents(
      action: keyof typeof tools,
      input: unknown,
      stages: string[],
      headers: Record<string, string> = {},
      friction?: [rule: string, message: string],
    ) {
      spy.mockClear();
      const route = mcp ? "/mcp" : "/api/v1/" + action;
      const response = await request(
        route,
        mcp ? toolCall(tools[action], input) : input,
        key,
        {
          "x-ops-telemetry-test": "1",
          Referer: origin + "/workspace/" + key,
          ...headers,
        },
      );
      const expected =
        mcp ? ["mcp_call", ...stages] : stages;
      expect(
        spy.mock.calls.map(([url, init]) => {
          expect(url).toBe("https://ops.pistacks.com/v1/ingest");
          const sent = new Headers(init?.headers);
          expect(sent.get("X-PiStack-Internal")).toBe(
            headers["X-PiStack-Internal"] ?? null,
          );
          expect(sent.has("Referer")).toBe(false);
          expect(sent.has("Authorization")).toBe(false);
          return JSON.parse(String(init?.body));
        }),
      ).toEqual([
        ...expected.map((stage) => ({
          app: "clearsheet-mcp",
          kind: "funnel",
          route,
          stage,
          ...(stage === "mcp_call"
            ? {
                tool: tools[action],
                client: "unknown",
                toolName: tools[action],
                clientInfo: { name: "unknown" },
              }
            : {}),
        })),
        ...(friction
          ? [
              {
                app: "clearsheet-mcp",
                kind: "friction",
                route,
                category: "verifier_fail",
                rule: friction[0],
                message: friction[1],
              },
            ]
          : []),
      ]);
      return mcp && response.result
        ? JSON.parse(response.result.content[0].text)
        : response;
    }

    const proven = ["real_run", "own_data_success"];
    const compiled = [...proven, "own_data_compile_success"];
    const result = await checkEvents("compile", book, compiled);
    expect(result).toMatchObject({
      ok: true,
      creditsCharged: 1,
      verification: { zeroErrorProof: true },
      xlsxBase64: expect.stringMatching(/^UEs/),
    });
    await checkEvents("compile", book, compiled, { "X-PiStack-Internal": "1" });
    expect(
      await checkEvents("compile", book, compiled, {
        "X-ClearSheet-Sample": "1",
      }),
    ).toMatchObject({ ok: true, creditsCharged: 1 });
    await checkEvents("verify", sample, ["sample_run"]);
    await checkEvents("verify", book, proven);
    const chart = {
      type: "bar",
      labels: ["A"],
      series: [{ name: "Units", values: [99] }],
    };
    expect(await checkEvents("chart", { chart }, proven)).toMatchObject({
      ok: true,
    });
    await checkEvents(
      "chart",
      { chart: sample.charts[0], sheets: sample.sheets },
      proven,
    );
    expect(await checkEvents("credits/balance", undefined, [])).toMatchObject({
      ok: true,
    });
    const invalid = await checkEvents(
      "compile",
      { sheets: [] },
      [],
      {},
      mcp ? undefined : ["input_error", "sheets"],
    );
    expect(mcp ? invalid.error.code : invalid.status).toBe(mcp ? -32602 : 400);
    const failed = {
      sheets: [{ name: "PrivateSheet", cells: { A1: "=1/0" } }],
    };
    expect(
      await checkEvents("compile", failed, ["real_run"], {}, [
        "#DIV/0!",
        "#DIV/0!",
      ]),
    ).toMatchObject({
      ok: false,
      verification: { zeroErrorProof: false },
      creditsCharged: 0,
    });
  },
);

it.each([
  "/",
  "/health",
  "/server.json",
  "/.well-known/mcp.json",
  "/robots.txt",
  "/sitemap.xml",
  "/icon.svg",
  "/icon-400.png",
  "/style.css",
  "/app.js",
  "/import.js",
  "/sample.json",
  "/api/v1/credits/balance",
])("HEAD %s returns GET metadata without a body", async (path) => {
  const get = await exports.default.fetch(origin + path);
  const head = await exports.default.fetch(origin + path, { method: "HEAD" });
  expect(head.status).toBe(200);
  expect(await head.text()).toBe("");
  expect(head.headers.get("content-type")).toBeTruthy();
  for (const header of [
    "content-type",
    "cache-control",
    "etag",
    "content-security-policy",
  ])
    expect(head.headers.get(header)).toBe(get.headers.get(header));
  if (path === "/")
    expect(head.headers.get("content-security-policy")).toContain(
      "script-src 'self'",
    );
});

it("keeps HEAD /mcp POST-only", async () => {
  const head = await exports.default.fetch(origin + "/mcp", { method: "HEAD" });
  expect(head.status).toBe(405);
  expect(head.headers.get("allow")).toBe("POST");
  expect(await head.text()).toBe("");
});

it("returns actionable MCP errors and keeps private fields out of friction", async () => {
  const spy = vi.spyOn(globalThis, "fetch").mockResolvedValue(new Response());
  const call = (args: unknown) =>
    request("/mcp", toolCall("verify_workbook_spec", args), undefined, {
      "x-ops-telemetry-test": "1",
    });
  expect((await call({ sheets: [{ rows: [[1]] }] })).error).toMatchObject({
    code: -32602,
    message: expect.stringMatching(
      /Invalid tool arguments: sheets\.0\.name .+/,
    ),
  });
  await call({
    sheets: [{ name: "Private", cells: { PrivateAddress: "PrivateValue" } }],
  });
  const sheet = { name: "Private", rows: [[1]] };
  expect((await call({ sheets: [sheet, sheet] })).error.code).toBe(-32602);
  expect(spy).toHaveBeenCalledTimes(3);
  for (const [, init] of spy.mock.calls) {
    expect(JSON.parse(String(init?.body)).stage).toBe("mcp_call");
    expect(String(init?.body)).not.toContain("Private");
  }
});

it.each(["spec", "workbook"])(
  "normalizes only unambiguous %s wrappers and data rows",
  async (wrapper) => {
    const sheet = { name: "Data", data: [[2, "=A1*2"]] };
    const input = { [wrapper]: { sheets: [sheet] } };
    const r = await request("/mcp", toolCall("verify_workbook_spec", input));
    expect(JSON.parse(r.result.content[0].text).values["Data!B1"]).toBe(4);
    expect(await post("compile", input)).toMatchObject({
      isSample: false,
      status: 402,
      creditsCharged: 0,
    });
    expect(await post("compile", { [wrapper]: sample })).toMatchObject({
      isSample: true,
      creditsCharged: 0,
    });
    for (const invalid of [
      { ...input, extra: true },
      { sheets: [{ ...sheet, rows: [] }] },
      { sheets: [{ ...sheet, extra: true }] },
      { sheets: [{ ...sheet, data: "bad" }] },
    ])
      expect(await post("verify", invalid)).toMatchObject({ status: 400 });
    for (const name of ["check_credit_balance", "render_verified_svg_chart"])
      expect((await request("/mcp", toolCall(name, input))).error.code).toBe(
        -32602,
      );
  },
);

it("excludes broken samples and logs only real formula and assertion codes", async () => {
  const spy = vi.spyOn(globalThis, "fetch").mockResolvedValue(new Response());
  const headers = { "x-ops-telemetry-test": "1", "X-ClearSheet-Sample": "1" };
  await request("/api/v1/verify", broken, undefined, headers);
  await request(
    "/mcp",
    toolCall("compile_verified_xlsx", { spec: broken }),
    undefined,
    headers,
  );
  const sheets = [{ name: "Private", rows: [["=1/0"]] }];
  await request(
    "/api/v1/chart",
    { chart: { type: "bar" }, sheets },
    undefined,
    headers,
  );
  await request(
    "/mcp",
    toolCall("verify_workbook_spec", {
      ...sample,
      assertions: [{ label: "Private", formula: "1=2" }],
    }),
    undefined,
    headers,
  );
  const events = spy.mock.calls.map(([, init]) =>
    JSON.parse(String(init?.body)),
  );
  expect(
    events.filter((e) => e.kind === "friction").map((e) => e.rule),
  ).toEqual(["#DIV/0!", "assertion"]);
  expect(JSON.stringify(events)).not.toContain("Private");
});

it("normalizes common LLM MCP sheet shapes and returns actionable hints when empty", async () => {
  const cases = [
    // JSON-stringified sheets array
    {
      sheets: JSON.stringify([{ name: "Data", rows: [[5, "=A1*3"]] }]),
    },
    // Single sheet object passed directly as sheets
    {
      sheets: { name: "Data", rows: [[5, "=A1*3"]] },
    },
    // Named sheet map { SheetName: rows }
    {
      sheets: { Data: [[5, "=A1*3"]] },
    },
    // Top-level single sheet without sheets wrapper
    {
      name: "Data",
      rows: [[5, "=A1*3"]],
    },
    // worksheets alias + values (Google Sheets convention)
    {
      worksheets: [{ name: "Data", values: [[5, "=A1*3"]] }],
    },
    // headers + rows split
    {
      sheets: [{ name: "Data", headers: ["Qty", "Total"], rows: [[5, "=A2*3"]] }],
    },
    // JSON-stringified rows inside sheet
    {
      sheets: [{ name: "Data", rows: JSON.stringify([[5, "=A1*3"]]) }],
    },
  ];
  for (const args of cases) {
    const r = await request("/mcp", toolCall("verify_spreadsheet_formulas", args));
    expect(r.error).toBeUndefined();
    const body = JSON.parse(r.result.content[0].text);
    expect(body.ok).toBe(true);
    expect(Object.values(body.values)).toContain(15);
  }
  // Empty sheet without rows or cells returns actionable custom message + example
  const bad = await request(
    "/mcp",
    toolCall("compile_verified_xlsx", { sheets: [{ name: "Empty" }] }),
  );
  expect(bad.error.code).toBe(-32602);
  expect(bad.error.message).toContain("Sheet must include 'rows'");
  expect(bad.error.message).toContain('Example: {"sheets":');
});

it("coerces additional real-world LLM MCP shapes without weakening strict validation", async () => {
  const validCases = [
    // Top-level unnamed sheet (rows / data / cells / columns / stringified rows)
    { rows: [[5, "=A1*3"]] },
    { data: [[5, "=A1*3"]] },
    { cells: { A1: 5, B1: "=A1*3" } },
    { columns: ["Qty", "Total"], rows: [[5, "=A2*3"]] },
    { rows: JSON.stringify([[5, "=A1*3"]]) },
    // Bare array of sheet objects
    [{ name: "Data", rows: [[5, "=A1*3"]] }],
    // spec / workbook wrapping worksheets or top-level sheet
    { workbook: { worksheets: [{ name: "Data", rows: [[5, "=A1*3"]] }] } },
    { workbook: { sheet: { name: "Data", rows: [[5, "=A1*3"]] } } },
    { spec: { rows: [[5, "=A1*3"]] } },
    // singular sheet alias and named sheet map with sparse A1 cell map
    { sheet: { name: "Data", rows: [[5, "=A1*3"]] } },
    { sheets: { Data: { A1: 5, B1: "=A1*3" } } },
    // sheetName / sheet_name / title aliases and fields header alias
    { sheets: [{ sheetName: "Data", rows: [[5, "=A1*3"]] }] },
    { sheets: [{ sheet_name: "Data", rows: [[5, "=A1*3"]] }] },
    { sheets: [{ title: "Data", rows: [[5, "=A1*3"]] }] },
    {
      sheets: [
        {
          sheet_name: "Data",
          fields: ["Qty", "Total"],
          records: [{ Total: "=A2*3", Qty: 5 }],
        },
      ],
    },
    // JSON-stringified data / headers / columns
    {
      sheets: [
        {
          name: "Data",
          columns: JSON.stringify(["Qty", "Total"]),
          data: JSON.stringify([[5, "=A2*3"]]),
        },
      ],
    },
    // Row-object arrays (rows / records) and named sheet map with row objects
    {
      sheets: [
        {
          name: "Data",
          rows: [
            { Item: "Tea", Qty: 5, Total: "=B2*3" },
            { Item: "Cup", Qty: 2 },
          ],
        },
      ],
    },
    {
      sheets: [
        {
          name: "Data",
          columns: ["Qty", "Total"],
          records: [{ Total: "=A2*3", Qty: 5 }],
        },
      ],
    },
    {
      sheets: {
        Data: [{ Qty: 5, Total: "=A2*3" }],
      },
    },
    // Sparse cells as array of { cell | ref | address } objects (and stringified)
    {
      sheets: [
        {
          name: "Data",
          cells: [
            { cell: "A1", value: 5 },
            { ref: "B1", formula: "=A1*3" },
          ],
        },
      ],
    },
    {
      sheets: [
        {
          name: "Data",
          cells: JSON.stringify([
            { address: "A1", value: 5 },
            { address: "B1", formula: "=A1*3" },
          ]),
        },
      ],
    },
  ];
  for (const args of validCases) {
    const r = await request(
      "/mcp",
      toolCall("verify_spreadsheet_formulas", args),
    );
    expect(r.error, JSON.stringify(args)).toBeUndefined();
    const body = JSON.parse(r.result.content[0].text);
    expect(body.ok, JSON.stringify(args)).toBe(true);
    expect(Object.values(body.values), JSON.stringify(args)).toContain(15);
  }

  // Formula errors inside coerced shapes are still caught and never charged
  const brokenCoerced = await request(
    "/mcp",
    toolCall("compile_verified_xlsx", {
      sheets: [
        {
          name: "Data",
          cells: [{ cell: "A1", formula: "=1/0" }],
        },
      ],
    }),
  );
  expect(brokenCoerced.error).toBeUndefined();
  expect(JSON.parse(brokenCoerced.result.content[0].text)).toMatchObject({
    ok: false,
    creditsCharged: 0,
    verification: {
      zeroErrorProof: false,
      errors: [{ cell: "Data!A1", code: "#DIV/0!" }],
    },
  });

  // Single unnamed sheet passed directly as sheets must NOT treat "rows" as a sheet name
  const unnamedSheetsObj = await request(
    "/mcp",
    toolCall("verify_spreadsheet_formulas", {
      sheets: { rows: [[5, "=A1*3"]] },
    }),
  );
  expect(unnamedSheetsObj.error.code).toBe(-32602);
  expect(unnamedSheetsObj.error.message).toContain("sheets.0.name");
  expect(unnamedSheetsObj.error.message).toContain('Example: {"sheets":');

  // Strict validation rejects ambiguous aliases, duplicates, and unknown keys
  const invalidCases = [
    { rows: [[1]], extra: true },
    {
      sheet: { name: "S", rows: [[1]] },
      worksheets: [{ name: "S", rows: [[1]] }],
    },
    { sheets: [{ name: "S", sheetName: "S2", title: "S3", rows: [[1]] }] },
    { sheets: [{ sheetName: "S", sheet_name: "S2", rows: [[1]] }] },
    { sheets: [{ name: "S", data: [[1]], values: [[1]] }] },
    { sheets: [{ name: "S", headers: ["A"], columns: ["A"], rows: [[1]] }] },
    { sheets: [{ name: "S", headers: ["A"], fields: ["A"], rows: [[1]] }] },
    {
      sheets: [
        {
          name: "S",
          cells: [
            { cell: "A1", value: 1 },
            { cell: "A1", value: 2 },
          ],
        },
      ],
    },
    {
      sheets: [
        {
          name: "S",
          cells: [{ cell: "A1", value: 1, extra: true }],
        },
      ],
    },
    // __proto__ keys must never pollute prototypes or bypass strict validation
    {
      sheets: [
        {
          name: "S",
          cells: [
            { cell: "A1", value: 1 },
            { cell: "__proto__", value: 2 },
          ],
        },
      ],
    },
    JSON.parse('{"__proto__":{"polluted":true},"rows":[["A"],[1]]}'),
    // Non-string columns/headers with row-objects must not be silently dropped
    {
      sheets: [
        {
          name: "S",
          columns: [{ key: "Qty" }],
          records: [{ Qty: 5 }],
        },
      ],
    },
    // Non-string name on single-sheet shorthand must not be silently overwritten
    { name: 123, rows: [[1]] },
  ];
  for (const args of invalidCases) {
    const r = await request(
      "/mcp",
      toolCall("verify_spreadsheet_formulas", args),
    );
    expect(r.error?.code, JSON.stringify(args)).toBe(-32602);
    expect(r.error?.message, JSON.stringify(args)).toContain(
      'Example: {"sheets":',
    );
  }

  // render_verified_svg_chart supports bare chart object, JSON-stringified chart, and returns chart example on error
  for (const args of [
    {
      type: "bar",
      labels: ["Q1"],
      series: [{ name: "Units", values: [99] }],
    },
    {
      chart: JSON.stringify({
        type: "bar",
        labels: ["Q1"],
        series: [{ name: "Units", values: [99] }],
      }),
    },
  ]) {
    const r = await request(
      "/mcp",
      toolCall("render_verified_svg_chart", args),
    );
    expect(r.error).toBeUndefined();
    expect(JSON.parse(r.result.content[0].text).svg).toContain("Units");
  }
  for (const args of [
    { type: "bar", extra: true },
    JSON.parse(
      '{"__proto__":{"polluted":true},"type":"bar","labels":["Q1"],"series":[{"name":"Units","values":[99]}]}',
    ),
  ]) {
    const badChart = await request(
      "/mcp",
      toolCall("render_verified_svg_chart", args),
    );
    expect(badChart.error.code, JSON.stringify(args)).toBe(-32602);
    expect(badChart.error.message, JSON.stringify(args)).toContain(
      'Example: {"chart":',
    );
  }
});

it("serves machine-readable server card, llms.txt, and /api/v1/config with live checkout packs", async () => {
  const cardRes = await exports.default.fetch(
    origin + "/.well-known/mcp/server-card.json",
  );
  expect(cardRes.status).toBe(200);
  const card = await cardRes.json<{
    serverInfo: { name: string; version: string };
    transport: { type: string; endpoint: string };
    tools: { name: string }[];
  }>();
  expect(card.serverInfo.name).toBe("io.github.nsangwan/clearsheet-mcp");
  expect(card.transport).toEqual({
    type: "streamable-http",
    endpoint: "https://clearsheet.pistacks.com/mcp",
  });
  expect(card.tools.map((t) => t.name)).toContain("compile_verified_xlsx");

  const configRes = await exports.default.fetch(origin + "/api/v1/config");
  expect(configRes.status).toBe(200);
  const cfg = await configRes.json<{
    ok: boolean;
    mcpEndpoint: string;
    discovery: Record<string, string>;
    pricing: { freeCredits: number; packs: { id: string; checkoutUrl: string }[] };
  }>();
  expect(cfg.ok).toBe(true);
  expect(cfg.mcpEndpoint).toBe("https://clearsheet.pistacks.com/mcp");
  expect(cfg.discovery.serverCard).toBe(
    "https://clearsheet.pistacks.com/.well-known/mcp/server-card.json",
  );
  expect(cfg.discovery.llmsTxt).toBe("https://clearsheet.pistacks.com/llms.txt");
  expect(cfg.pricing.freeCredits).toBe(0);
  expect(cfg.pricing.packs.map((p) => p.checkoutUrl)).toEqual([
    packs.CS5H.checkoutUrl,
    packs.CS2K.checkoutUrl,
  ]);

  const llmsRes = await exports.default.fetch(origin + "/llms.txt");
  expect(llmsRes.status).toBe(200);
  expect(llmsRes.headers.get("content-type")).toContain("text/plain");
  const llms = await llmsRes.text();
  expect(llms).toContain("https://clearsheet.pistacks.com/mcp");
  expect(llms).toContain(packs.CS5H.checkoutUrl);
  expect(llms).toContain(packs.CS2K.checkoutUrl);
  expect(llms).toMatch(/CS5H.*\$10 one-time[\s\S]*CS2K.*\$29[\s\S]*Wise B2B invoice: mailto:/);
  expect(llms).toContain("/api/v1/credits/redeem");
});


it("returns actionable refine messages without recording verifier failures", async () => {
  const spy = vi.spyOn(globalThis, "fetch").mockResolvedValue(new Response());
  const call = (args: unknown) =>
    request("/mcp", toolCall("compile_verified_xlsx", args), undefined, {
      "x-ops-telemetry-test": "1",
    });

  const emptySheet = await call({ sheets: [{ name: "Empty" }] });
  expect(emptySheet.error.code).toBe(-32602);
  expect(emptySheet.error.message).toContain(
    "sheets.0 Sheet must include 'rows' (2D array) or 'cells' (A1 address map)",
  );
  expect(emptySheet.error.message).toContain('Example: {"sheets":');

  const dualCell = await call({
    sheets: [
      {
        name: "PrivateSheet",
        cells: { A1: { value: 1, formula: "=1" } },
      },
    ],
  });
  expect(dualCell.error.code).toBe(-32602);
  expect(dualCell.error.message).toContain(
    "Cell object must set either 'value' or 'formula', not both",
  );
  expect(dualCell.error.message).toContain('Example: {"sheets":');

  expect(spy).toHaveBeenCalledTimes(2);
  for (const [, init] of spy.mock.calls) {
    expect(JSON.parse(String(init?.body)).stage).toBe("mcp_call");
    expect(String(init?.body)).not.toContain("Private");
  }
});

it("normalizes wrappers, aliases, stringified shapes, and named maps for /mcp sheets", async () => {
  const validShapes: unknown[] = [
    // JSON-stringified array, single sheet object, named map, and double-stringified array
    { sheets: JSON.stringify([{ name: "Revenue", rows: [[5, "=A1*3"]] }]) },
    { sheets: JSON.stringify({ name: "Revenue", rows: [[5, "=A1*3"]] }) },
    {
      sheets: JSON.stringify({
        Revenue: [[5, "=A1*3"]],
        Costs: [[2, "=A1*2"]],
      }),
    },
    {
      sheets: JSON.stringify(
        JSON.stringify([{ name: "Revenue", rows: [[5, "=A1*3"]] }]),
      ),
    },
    // Single sheet object instead of array
    { sheets: { name: "Revenue", cells: { A1: 5, B1: "=A1*3" } } },
    // Named map object with arrays, { cells }, and lowercase sheet name colliding with 'data'
    {
      sheets: {
        Revenue: [["Qty", "Total"], [5, "=A2*3"]],
        Costs: [["Qty", "Total"], [2, "=A2*2"]],
      },
    },
    {
      sheets: {
        Revenue: { cells: { A1: 5, B1: "=A1*3" } },
        Costs: { cells: { A1: 2, B1: "=A1*2" } },
      },
    },
    {
      sheets: {
        data: [[5, "=A1*3"]],
        summary: [[2, "=A1*2"]],
      },
    },
    // Nested wrappers: input, workbook, data, payload, multi-level, stringified, and array
    { input: { sheets: [{ name: "Revenue", rows: [[5, "=A1*3"]] }] } },
    { workbook: { sheets: [{ name: "Revenue", rows: [[5, "=A1*3"]] }] } },
    { data: { sheets: [{ name: "Revenue", rows: [[5, "=A1*3"]] }] } },
    { payload: { sheets: [{ name: "Revenue", rows: [[5, "=A1*3"]] }] } },
    { input: { data: { sheets: [{ name: "Revenue", rows: [[5, "=A1*3"]] }] } } },
    {
      payload: JSON.stringify({
        sheets: [{ name: "Revenue", rows: [[5, "=A1*3"]] }],
      }),
    },
    { input: [{ name: "Revenue", rows: [[5, "=A1*3"]] }] },
    // Common aliases: tabs, worksheets, tables, sheet
    { tabs: [{ name: "Revenue", rows: [[5, "=A1*3"]] }] },
    { tabs: { Revenue: [[5, "=A1*3"]] } },
    { tabs: JSON.stringify([{ name: "Revenue", rows: [[5, "=A1*3"]] }]) },
    { worksheets: [{ name: "Revenue", rows: [[5, "=A1*3"]] }] },
    { tables: [{ name: "Revenue", rows: [[5, "=A1*3"]] }] },
    { tables: { Revenue: { cells: { A1: 5, B1: "=A1*3" } } } },
    { sheet: { name: "Revenue", rows: [[5, "=A1*3"]] } },
  ];

  for (const args of validShapes) {
    const r = await request(
      "/mcp",
      toolCall("verify_spreadsheet_formulas", args),
    );
    expect(r.error, JSON.stringify(args)).toBeUndefined();
    const body = JSON.parse(r.result.content[0].text);
    expect(body.ok, JSON.stringify(args)).toBe(true);
    expect(Object.values(body.values), JSON.stringify(args)).toContain(15);
  }

  // Chart tool also accepts tabs/worksheets aliases and input/payload wrappers
  const chartRes = await request(
    "/mcp",
    toolCall("render_verified_svg_chart", {
      payload: {
        chart: { type: "bar", range: "Revenue!A1:B2" },
        tabs: [
          {
            name: "Revenue",
            rows: [
              ["Quarter", "Sales"],
              ["Q1", 15],
            ],
          },
        ],
      },
    }),
  );
  expect(chartRes.error).toBeUndefined();
  expect(JSON.parse(chartRes.result.content[0].text).svg).toContain("Sales");

  // Ambiguous aliases or alias alongside sheets must still be rejected
  for (const ambiguous of [
    { tabs: [{ name: "S", rows: [[1]] }], tables: [{ name: "S", rows: [[1]] }] },
    { sheets: [{ name: "S", rows: [[1]] }], tabs: [{ name: "S", rows: [[1]] }] },
  ]) {
    const r = await request(
      "/mcp",
      toolCall("verify_spreadsheet_formulas", ambiguous),
    );
    expect(r.error?.code, JSON.stringify(ambiguous)).toBe(-32602);
  }
});

it("blocks prototype-pollution keys and excessive depth/size bounds during MCP normalization", async () => {
  const pollutionPayloads: unknown[] = [
    JSON.parse('{"__proto__":{"polluted":true},"sheets":[{"name":"S","rows":[[1]]}]}'),
    JSON.parse('{"constructor":{"prototype":{"polluted":true}},"sheets":[{"name":"S","rows":[[1]]}]}'),
    JSON.parse('{"prototype":{"polluted":true},"sheets":[{"name":"S","rows":[[1]]}]}'),
    JSON.parse('{"sheets":{"__proto__":[[1]]}}'),
    JSON.parse('{"sheets":{"constructor":[[1]]}}'),
    JSON.parse('{"sheets":{"prototype":[[1]]}}'),
    { sheets: '{"__proto__":[[1]]}' },
    { sheets: '{"constructor":{"cells":{"A1":1}}}' },
    { sheets: '{"prototype":{"cells":{"A1":1}}}' },
    {
      sheets: [
        { name: "S", cells: [{ cell: "constructor", value: 1 }] },
      ],
    },
    {
      sheets: [
        { name: "S", cells: [{ cell: "prototype", value: 1 }] },
      ],
    },
    JSON.parse('{"input":{"constructor":{"polluted":true},"sheets":[{"name":"S","rows":[[1]]}]}}'),
  ];

  for (const args of pollutionPayloads) {
    const r = await request(
      "/mcp",
      toolCall("verify_spreadsheet_formulas", args),
    );
    expect(r.error?.code, JSON.stringify(args)).toBe(-32602);
    expect(r.error?.message, JSON.stringify(args)).toContain("Forbidden key");
    expect(({} as Record<string, unknown>).polluted).toBeUndefined();
  }

  // check_credit_balance also rejects prototype-pollution keys
  const balancePollute = await request(
    "/mcp",
    toolCall(
      "check_credit_balance",
      JSON.parse('{"constructor":{"prototype":{"polluted":true}}}'),
    ),
  );
  expect(balancePollute.error?.code).toBe(-32602);

  // Excessive wrapper depth (> 4 wrappers) is rejected
  const deepWrapper = {
    input: {
      payload: {
        data: {
          workbook: {
            spec: { sheets: [{ name: "S", rows: [[1]] }] },
          },
        },
      },
    },
  };
  expect(
    (await request("/mcp", toolCall("verify_spreadsheet_formulas", deepWrapper)))
      .error?.code,
  ).toBe(-32602);

  // Excessive object nesting (> 16 levels) is rejected cleanly by depth cap
  let nested: Record<string, unknown> = { sheets: [{ name: "S", rows: [[1]] }] };
  for (let i = 0; i < 20; i++) nested = { input: nested };
  const deepRes = await request(
    "/mcp",
    toolCall("verify_spreadsheet_formulas", nested),
  );
  expect(deepRes.error?.code).toBe(-32602);
  expect(deepRes.error?.message).toContain("maximum depth");

  // Direct normalizeWorkbookInput call rejects oversized (> 512 KB) JSON string
  const { normalizeWorkbookInput } = await import("../src/mcp");
  expect(() =>
    normalizeWorkbookInput({ sheets: "[" + "1,".repeat(260_000) + "1]" }),
  ).toThrow(/512 KB/);
});

it.each([
  "compile_verified_xlsx",
  "verify_spreadsheet_formulas",
  "render_verified_svg_chart",
  "check_credit_balance",
  "unknown",
])("includes checkout and Wise links in %s repair hints", async (name) => {
  const { error } = await request("/mcp", toolCall(name, { invalid: true }));
  expect(error.code).toBe(-32602);
  const { repairHint, _meta } = error.data;
  expect(_meta.upgrade.wiseB2bUrl).toMatch(/^mailto:.*Wise/);
  for (const link of [
    packs.CS5H.checkoutUrl,
    packs.CS2K.checkoutUrl,
    _meta.upgrade.wiseB2bUrl,
  ])
    expect(repairHint).toContain(link);
});

it("returns actionable -32602 repairHint, minimalValidExample, and Polar upgrade URLs when sheets is invalid", async () => {
  for (const invalid of [
    {},
    { sheets: null },
    { sheets: "not-valid-json" },
    { sheets: 42 },
    { sheets: {} },
  ]) {
    const r = await request(
      "/mcp",
      toolCall("compile_verified_xlsx", invalid),
    );
    expect(r.error?.code, JSON.stringify(invalid)).toBe(-32602);
    expect(r.error?.message, JSON.stringify(invalid)).toContain("Example:");
    expect(r.error?.message, JSON.stringify(invalid)).toContain(
      packs.CS5H.checkoutUrl,
    );
    expect(r.error?.message, JSON.stringify(invalid)).toContain(
      packs.CS2K.checkoutUrl,
    );
    expect(r.error?.data?.repairHint).toContain("sheets");
    expect(r.error?.data?.minimalValidExample).toMatchObject({
      sheets: [{ name: "Sheet1", rows: expect.any(Array) }],
    });
    expect(r.error?.data?.upgrade).toMatchObject({
      freeCredits: 0,
      CS5H: packs.CS5H.checkoutUrl,
      CS2K: packs.CS2K.checkoutUrl,
    });

    expect(r.error.data.repairHint).not.toContain(packs.CS5H.polarUrl);
    expect(r.error.data.repairHint).toContain(JSON.stringify(r.error.data.minimalValidExample));
    // The returned minimalValidExample must itself be valid and runnable
    const retry = await request(
      "/mcp",
      toolCall("verify_spreadsheet_formulas", r.error.data.minimalValidExample),
    );
    expect(retry.error).toBeUndefined();
    expect(JSON.parse(retry.result.content[0].text).ok).toBe(true);
  }

  // Row-objects with a 'name' property under top-level 'data' must remain a single sheet, not unwrap as sheets[]
  const dataRowObjects = await request(
    "/mcp",
    toolCall("verify_spreadsheet_formulas", {
      data: [
        { name: "Tea", amount: 10 },
        { name: "Coffee", amount: 20 },
      ],
    }),
  );
  expect(dataRowObjects.error).toBeUndefined();
  const dataBody = JSON.parse(dataRowObjects.result.content[0].text);
  expect(dataBody.ok).toBe(true);
  expect(dataBody.values["Sheet1!A1"]).toBe("name");
  expect(dataBody.values["Sheet1!B2"]).toBe(10);
  expect(dataBody.values["Sheet1!B3"]).toBe(20);

  // Post-validation runtime InputError (e.g. duplicate sheet name) must not emit sheets-shape repairHint
  const dupSheet = { name: "Dup", rows: [[1]] };
  const runtimeErr = await request(
    "/mcp",
    toolCall("verify_spreadsheet_formulas", { sheets: [dupSheet, dupSheet] }),
  );
  expect(runtimeErr.error?.code).toBe(-32602);
  expect(runtimeErr.error?.data?.repairHint).not.toContain(
    "Pass 'sheets' as a non-empty array",
  );
  expect(runtimeErr.error?.data?.repairHint).toContain("workbook input error");
});

it("sends bare MCP rules even when legacy callers supply route prefixes", async () => {
  const { reportOps } = await import("../src/opsTelemetry");
  const spy = vi.spyOn(globalThis, "fetch").mockResolvedValue(new Response());
  const req = new Request(origin + "/mcp", {
    headers: { "x-ops-telemetry-test": "1" },
  });
  for (const rule of [
    "arg:sheets",
    "/mcp::arg:sheets",
    "/mcp::/mcp::arg:sheets.0",
    "/mcp::/mcp::arg:sheets",
  ]) {
    await reportOps(
      {
        app: "clearsheet-mcp",
        kind: "friction",
        route: "/mcp",
        category: "verifier_fail",
        rule,
        message: "invalid_type",
      },
      req,
    );
  }
  expect(
    spy.mock.calls.map(([, init]) => {
      const { route, rule } = JSON.parse(String(init?.body));
      return route + "::" + rule;
    }),
  ).toEqual(["/mcp::arg:sheets", "/mcp::arg:sheets", "/mcp::arg:sheets.0", "/mcp::arg:sheets"]);
});

it("preserves single rows and records in MCP sheet aliases", async () => {
  const r = await request(
    "/mcp",
    toolCall("verify_spreadsheet_formulas", {
      sheets: [
        { title: "Flat", data: [2, "=A1*3", false] },
        { sheetName: "Record", values: { Item: "Tea", Qty: 0 } },
        { name: "Json", rows: '{"Label":"Coffee"}' },
      ],
    }),
  );
  expect(r.error).toBeUndefined();
  expect(JSON.parse(r.result.content[0].text).values).toMatchObject({
    "Flat!B1": 6,
    "Flat!C1": false,
    "Record!A1": "Item",
    "Record!A2": "Tea",
    "Record!B2": 0,
    "Json!A2": "Coffee",
  });
});

it("rejects ambiguous or unsafe single rows and gives a runnable sheet repair", async () => {
  const call = (args: unknown) =>
    request("/mcp", toolCall("verify_spreadsheet_formulas", args));
  for (const sheet of [
    { name: "Empty" },
    { name: "S", data: {} },
    { name: "S", headers: ["Item"], rows: {} },
    { name: "S", rows: [1, [2]] },
    { name: "S", data: [1], values: [2] },
    { name: "S", values: '{"__proto__":1}' },
    { name: "S", rows: Array.from({ length: 100 }, (_, i) => ({ [i]: i })) },
  ]) {
    const r = await call({ sheets: [sheet] });
    expect(r.error?.code).toBe(-32602);
    expect(r.error.data.repairHint).toContain("rows");
  }
  const invalid = await call({ sheets: [{ title: "Empty" }] });
  expect(invalid.error.data.repairHint).toContain("sheets.0");
  expect(invalid.error.message).toContain(packs.CS5H.checkoutUrl);
  expect(invalid.error.message).toContain(packs.CS2K.checkoutUrl);
  expect(
    invalid.error.data.repairHint.split(" Example:")[0].length,
  ).toBeLessThan(150);
  const retry = await call(invalid.error.data.minimalValidExample);
  expect(JSON.parse(retry.result.content[0].text).ok).toBe(true);
});
const buyer = "buyer@example.org";
function order(product: string = packs.CS5H.product) {
  return {
    id: crypto.randomUUID(),
    product_id: product,
    organization_id,
    customer: { email: buyer },
  };
}
function grant(order_id: string, license_key_id: string) {
  return {
    order_id,
    benefit: { type: "license_keys", organization_id },
    properties: { license_key_id },
    is_granted: true,
  };
}
async function rawHook(
  method: string,
  body?: string,
  headers?: Record<string, string>,
  secret = "test-only",
  host = "https://clearsheet.pistacks.com",
) {
  const ctx = createExecutionContext();
  const response = await worker.fetch(
    new Request(host + "/api/webhooks/polar", { method, body, headers }),
    Object.assign(Object.create(env), { POLAR_WEBHOOK_SECRET: secret }),
    ctx,
  );
  await waitOnExecutionContext(ctx);
  return response.status;
}
async function signedHeaders(
  body: string,
  secret = "test-only",
  timestamp = String(Math.floor(Date.now() / 1000)),
) {
  const id = crypto.randomUUID();
  const enc = new TextEncoder();
  const key = await crypto.subtle.importKey(
    "raw",
    enc.encode(secret),
    { name: "HMAC", hash: "SHA-256" },
    false,
    ["sign"],
  );
  const sig = await crypto.subtle.sign(
    "HMAC",
    key,
    enc.encode([id, timestamp, body].join(".")),
  );
  return {
    "webhook-id": id,
    "webhook-timestamp": timestamp,
    "webhook-signature": "v1," + Buffer.from(sig).toString("base64"),
  };
}
async function hook(type: string, data: unknown) {
  const body = JSON.stringify({ type, data });
  expect(await rawHook("POST", body, await signedHeaders(body))).toBe(200);
}
it("rejects replayable body-only signatures and checks size before origin", async () => {
  const body = "{}";
  const { createHmac } = await import("node:crypto");
  const digest = createHmac("sha256", "test-only").update(body).digest("hex");
  expect(await rawHook("POST", body, { "x-polar-signature": digest })).toBe(
    401,
  );
  const headers = { Origin: "https://other.example" };
  expect(await rawHook("POST", body, headers)).toBe(401);
  expect(await rawHook("POST", "x".repeat(262145), headers)).toBe(413);
});
it("ignores benefit revocations with unrelated or conflicting nested products", async () => {
  const purchase = order();
  for (const product of [{ id: "other" }, { id: packs.CS2K.product }]) {
    await hook("benefit_grant.revoked", {
      ...grant(purchase.id, crypto.randomUUID()),
      product,
      product_id: product.id === "other" ? undefined : purchase.product_id,
    });
  }
  await hook("order.paid", purchase);
  expect(await recover(purchase.id, crypto.randomUUID())).toMatchObject({
    creditsAdded: 500,
  });
});
it.each([true, false])(
  "checks Standard Webhooks with encoded=%s",
  async (encoded) => {
    const raw = "tést-local-水";
    const secret = encoded
      ? "whsec_" + Buffer.from(raw).toString("base64")
      : raw;
    const body = JSON.stringify({ type: "unhandled", data: order() });
    const headers = await signedHeaders(body, raw);
    const sig = headers["webhook-signature"];
    headers["webhook-signature"] = "v1,!!! v1,AA== v2,ignored " + sig;
    expect(await rawHook("POST", body, headers, secret)).toBe(200);
    expect(await rawHook("POST", body + " ", headers, secret)).toBe(401);
    expect(await rawHook("POST", "\uFEFF" + body, headers, secret)).toBe(401);
    headers["webhook-signature"] = sig + ",junk";
    expect(await rawHook("POST", body, headers, secret)).toBe(401);
    const now = Math.floor(Date.now() / 1000);
    for (const ts of [now - 301, now + 310, now + ".0", now + "e0", "NaN"]) {
      expect(
        await rawHook(
          "POST",
          body,
          await signedHeaders(body, raw, String(ts)),
          secret,
        ),
      ).toBe(401);
    }
  },
);
it("queues one paid event per order without optional metadata or billing_reason", async () => {
  const spy = vi.spyOn(globalThis, "fetch").mockResolvedValue(new Response());
  const ledger = env.BILLING_LEDGER.getByName("global-v1");
  const id = crypto.randomUUID();
  await hook("order.created", { id, product_id: packs.CS5H.product });
  await hook("order.paid", { id, product_id: "other" });
  expect(await runDurableObjectAlarm(ledger)).toBe(false);
  const body = JSON.stringify({
    type: "order.paid",
    data: {
      id,
      paid: true,
      total_amount: 2900,
      net_amount: 2700,
      product: { id: packs.CS2K.product },
    },
  });
  await Promise.all(
    Array.from({ length: 5 }, async () => {
      expect(
        await rawHook("POST", body, {
          ...(await signedHeaders(body)),
          "User-Agent": "PolarBot",
        }),
      ).toBe(200);
    }),
  );
  expect(await runDurableObjectAlarm(ledger)).toBe(true);
  expect(spy).toHaveBeenCalledTimes(1);
  const [url, init] = spy.mock.calls[0];
  expect(url).toBe("https://ops.pistacks.com/v1/event");
  expect(init?.redirect).toBe("manual");
  expect(init?.headers).toEqual({
    "Content-Type": "application/json",
    "Idempotency-Key": await hash(id),
  });
  expect(JSON.parse(String(init?.body))).toEqual({
    app: "clearsheet-mcp",
    kind: "funnel",
    stage: "checkout_paid",
    paid: true,
    order_id: await hash(id),
    totalAmountCents: 2900,
    route: "/api/webhooks/polar",
    isBot: false,
  });
  await hook("order.paid", { id, product_id: packs.CS2K.product });
  expect(await runDurableObjectAlarm(ledger)).toBe(false);
});
it("suppresses unqualified paid events while preserving free pack fulfillment", async () => {
  const spy = vi.spyOn(globalThis, "fetch").mockResolvedValue(new Response());
  const ledger = env.BILLING_LEDGER.getByName("global-v1");
  const free = {
    ...order(),
    paid: true,
    total_amount: 0,
    discount_amount: 1000,
    subtotal_amount: 1000,
  };
  await hook("order.paid", free);
  expect(await recover(free.id, crypto.randomUUID())).toMatchObject({
    creditsAdded: 500,
  });
  for (const fields of [
    { paid: undefined },
    { paid: "true" },
    { paid: false },
    { id: " " },
    { id: "invalid" },
    { total_amount: undefined, net_amount: 1000 },
    { total_amount: 0, net_amount: 1000 },
    { total_amount: -1 },
    { total_amount: "1000" },
    { total_amount: 1.5 },
    { total_amount: Number.MAX_SAFE_INTEGER + 1 },
    { subtotal_amount: 1000, discount_amount: 1000 },
    { test: true },
    { is_sandbox: true },
    { livemode: false },
    { metadata: { internal: "1" } },
    { metadata: { source: "synthetic-run" } },
    { metadata: { environment: "preview" } },
  ]) {
    await hook("order.paid", {
      ...order(),
      paid: true,
      total_amount: 1000,
      ...fields,
    });
  }
  for (const preview of [true, false]) {
    const body = JSON.stringify({
      type: "order.paid",
      data: { ...order(), paid: true, total_amount: 1000 },
    });
    const headers: Record<string, string> = await signedHeaders(body);
    if (!preview) headers["X-PiStack-Internal"] = "1";
    expect(
      await rawHook(
        "POST",
        body,
        headers,
        "test-only",
        preview ? origin : undefined,
      ),
    ).toBe(200);
  }
  expect(await runDurableObjectAlarm(ledger)).toBe(false);
  expect(spy).not.toHaveBeenCalled();
});
it("discards legacy paid alarms without a signed total", async () => {
  const spy = vi.spyOn(globalThis, "fetch").mockResolvedValue(new Response());
  const ledger = env.BILLING_LEDGER.getByName("global-v1");
  await runInDurableObject(ledger, async (_, state) => {
    state.storage.sql.exec(
      "INSERT INTO pending_paid(id,due) VALUES(?,0)",
      crypto.randomUUID(),
    );
    await state.storage.setAlarm(Date.now() + 60000);
  });
  expect(await runDurableObjectAlarm(ledger)).toBe(true);
  expect(await runDurableObjectAlarm(ledger)).toBe(false);
  expect(spy).not.toHaveBeenCalled();
});
it("retries failed Ops delivery independently of redeemed credits", async () => {
  const spy = vi
    .spyOn(globalThis, "fetch")
    .mockResolvedValueOnce(new Response(null, { status: 503 }))
    .mockRejectedValueOnce(new Error("offline"))
    .mockResolvedValue(new Response(null, { status: 202 }));
  const ledger = env.BILLING_LEDGER.getByName("global-v1");
  const purchase = { ...order(), paid: true, total_amount: 1000 },
    key = crypto.randomUUID();
  await hook("order.paid", purchase);
  for (let i = 0; i < 2; i++) {
    expect(await runDurableObjectAlarm(ledger)).toBe(true);
    expect(await recover(purchase.id, key)).toMatchObject({
      creditsAdded: i ? 0 : 500,
    });
    await runInDurableObject(ledger, async (_, state) => {
      expect(await state.storage.getAlarm()).toBeGreaterThan(Date.now());
      state.storage.sql.exec("UPDATE pending_paid SET due=0");
    });
  }
  expect(await runDurableObjectAlarm(ledger)).toBe(true);
  expect(await runDurableObjectAlarm(ledger)).toBe(false);
  expect(spy).toHaveBeenCalledTimes(3);
  for (const [, init] of spy.mock.calls) {
    expect(new Headers(init?.headers).get("Idempotency-Key")).toBe(
      await hash(purchase.id),
    );
    expect(JSON.parse(String(init?.body)).isBot).toBe(false);
    expect(String(init?.body)).not.toContain(purchase.id);
  }
  expect(await recover(purchase.id, key)).toMatchObject({ creditsAdded: 0 });
});
const recover = (orderId: string, key: string, email = buyer) =>
  post("credits/recover", { orderId, email }, key);
it("limits webhook bytes before parsing and quietly rejects unsigned submissions", async () => {
  const spy = vi.spyOn(globalThis, "fetch").mockResolvedValue(new Response());
  for (const method of ["GET", "HEAD"]) expect(await rawHook(method)).toBe(405);
  const body = "é".repeat(128 * 1024);
  expect(
    await rawHook("POST", body, {
      "webhook-signature": " ",
      "x-ops-telemetry-test": "1",
    }),
  ).toBe(401);
  expect(await rawHook("POST", body + "x")).toBe(413);
  expect(spy).not.toHaveBeenCalled();
});
it("does not reveal order existence, owner or product through receipt failures", async () => {
  const key = crypto.randomUUID(),
    purchase = order();
  const missing = await recover(purchase.id, key);
  expect(missing).toMatchObject({ status: 400, error: "RECEIPT_UNAVAILABLE" });
  for (const data of [
    { ...purchase, product_id: "wrong" },
    { ...purchase, organization_id: "wrong" },
    { ...purchase, product: { id: packs.CS2K.product } },
    { ...purchase, paid: false },
  ]) {
    await hook("order.paid", data);
    expect(await recover(purchase.id, key)).toEqual(missing);
  }
  await hook("order.paid", purchase);
  expect(await recover(purchase.id, key, "wrong@example.com")).toEqual(missing);
  expect(await recover(purchase.id, key, buyer.toUpperCase())).toMatchObject({
    creditsAdded: 500,
  });
  expect(await recover(purchase.id, crypto.randomUUID())).toEqual(missing);
});
it("fills a missing receipt only once on a matching replay without requeueing payment", async () => {
  const spy = vi.spyOn(globalThis, "fetch").mockResolvedValue(new Response());
  const ledger = env.BILLING_LEDGER.getByName("global-v1");
  const p = { ...order(), paid: true, total_amount: 1000 },
    key = crypto.randomUUID();
  const missing = await recover(p.id, key);
  await hook("order.paid", { ...p, customer: null });
  expect(await runDurableObjectAlarm(ledger)).toBe(true);
  await hook("order.paid", { ...p, product_id: packs.CS2K.product });
  expect(await recover(p.id, key)).toEqual(missing);
  await hook("order.paid", p);
  await hook("order.paid", { ...p, customer: { email: "other@example.org" } });
  expect(await recover(p.id, key, "other@example.org")).toEqual(missing);
  expect(await recover(p.id, key)).toMatchObject({ creditsAdded: 500 });
  expect(await runDurableObjectAlarm(ledger)).toBe(false);
  expect(spy).toHaveBeenCalledTimes(1);
});
it("waits for signed payment even with a valid grant and isolates receipt pairs", async () => {
  const p = order(),
    other = order(),
    license = crypto.randomUUID(),
    key = crypto.randomUUID();
  vi.spyOn(globalThis, "fetch").mockImplementation(async () =>
    Response.json({ id: license, organization_id, status: "granted" }),
  );
  const redeem = () => post("credits/redeem", { licenseKey: "CS5H-test" }, key);
  const missing = await recover(p.id, key);
  const pending = await redeem();
  expect(pending).toMatchObject({ status: 400, error: "LICENSE_UNAVAILABLE" });
  await hook("benefit_grant.created", grant(p.id, license));
  await hook("order.paid", {
    ...other,
    customer: { email: "other@example.org" },
  });
  expect(await redeem()).toEqual(pending);
  expect(await recover(other.id, key)).toEqual(missing);
  await hook("order.paid", p);
  expect(await recover(p.id, key, "other@example.org")).toEqual(missing);
  expect(await redeem()).toMatchObject({ creditsAdded: 500 });
  expect(await recover(p.id, key)).toMatchObject({ creditsAdded: 0 });
  await hook("benefit_grant.updated", {
    ...grant(p.id, license),
    is_revoked: true,
  });
  await hook("order.paid", p);
  expect(await redeem()).toEqual(pending);
  expect(await recover(p.id, key)).toEqual(missing);
});
it("honors partial refunds and revoked grants ahead of delayed payment", async () => {
  const key = crypto.randomUUID();
  for (const refund of [true, false]) {
    const p = order();
    const missing = await recover(p.id, key);
    if (refund) await hook("order.paid", { ...p, refunded_amount: 1 });
    else
      await hook("benefit_grant.created", {
        ...grant(p.id, crypto.randomUUID()),
        is_revoked: true,
      });
    await hook("order.paid", p);
    expect(await recover(p.id, key)).toEqual(missing);
  }
});
it("shares one atomic claim across licenses and receipts and one final credit across REST and MCP", async () => {
  const purchase = order(),
    license = crypto.randomUUID(),
    key = crypto.randomUUID();
  await hook("order.paid", purchase);
  await hook("benefit_grant.created", grant(purchase.id, license));
  vi.spyOn(globalThis, "fetch").mockImplementation(async () =>
    Response.json({ id: license, organization_id, status: "granted" }),
  );
  expect(
    (await post("credits/redeem", { licenseKey: "CS2K-test" }, key)).status,
  ).toBe(400);
  const redeem = () => post("credits/redeem", { licenseKey: "CS5H-test" }, key);
  const claims = await Promise.all([redeem(), recover(purchase.id, key)]);
  expect(claims.map((c) => c.creditsAdded).sort()).toEqual([0, 500]);
  const ledger = env.BILLING_LEDGER.getByName("global-v1"),
    id = await hash("key:" + key);
  for (let i = 0; i < 499; i += 25)
    await Promise.all(
      Array.from({ length: Math.min(25, 499 - i) }, () => ledger.debit(id)),
    );
  const custom = { ...sample, report: false };
  expect((await post("verify", custom, key)).creditsRemaining).toBe(1);
  const [rest, mcp] = await Promise.all([
    post("compile", custom, key),
    request("/mcp", toolCall("compile_verified_xlsx", custom), key),
  ]);
  const results = [rest, JSON.parse(mcp.result.content[0].text)];
  expect(results.map((r) => r.creditsCharged).sort()).toEqual([0, 1]);
  expect(results.filter((r) => r.xlsxBase64)).toHaveLength(1);
  await hook("order.paid", purchase);
  expect((await redeem()).creditsRemaining).toBe(0);
});
it.each(["order.refunded", "benefit_grant.revoked"])(
  "makes %s terminal before and after payment without touching other packs",
  async (type) => {
    const key = crypto.randomUUID(),
      other = order(packs.CS2K.product);
    await hook("order.paid", other);
    await recover(other.id, key);
    for (const early of [true, false]) {
      const p = order(),
        g = grant(p.id, crypto.randomUUID());
      if (!early) {
        await hook("order.paid", p);
        expect((await recover(p.id, key)).creditsRemaining).toBe(2500);
      }
      await hook(type, type === "order.refunded" ? p : g);
      await hook("order.paid", p);
      await hook("benefit_grant.created", g);
      expect((await recover(p.id, key)).status).toBe(400);
      expect(
        (await post("credits/balance", undefined, key)).creditsRemaining,
      ).toBe(2000);
    }
  },
);
it("offers both pack redirects and upgrade metadata throughout MCP", async () => {
  const seen = new Set<string>();
  for (const alias of ["CS5H", "CS2K", "10", "29", "pack10", "polar"]) {
    const name = ["CS2K", "29"].includes(alias) ? "CS2K" : "CS5H";
    const pack = packs[name];
    expect(pack.checkoutUrl).toBe(
      "https://clearsheet.pistacks.com/checkout/" + name,
    );
    for (const prefix of ["/checkout/", "/api/checkout/"]) {
      for (const method of ["GET", "GET", "HEAD"]) {
        const r = await worker.fetch(
          new Request(
            origin + prefix + alias + "?email=private&reference_id=fixed",
            { method },
          ),
          env,
          createExecutionContext(),
        );
        expect(r.status).toBe(307);
        const location = new URL(r.headers.get("Location")!);
        const ref = location.searchParams.get("reference_id")!;
        expect(ref).toMatch(
          /^[a-f0-9]{8}-[a-f0-9]{4}-4[a-f0-9]{3}-[89ab][a-f0-9]{3}-[a-f0-9]{12}$/,
        );
        expect(seen.has(ref)).toBe(false);
        seen.add(ref);
        expect(location.href).toBe(pack.polarUrl + "?reference_id=" + ref);
      }
    }
  }
  for (const method of ["initialize", "tools/list", "tools/call"]) {
    const r = await request("/mcp", {
      ...toolCall("check_credit_balance", {}),
      method,
    });
    expect(r.result._meta.upgrade).toMatchObject({
      freeCredits: 0,
      wiseB2bUrl: expect.stringContaining("Wise"),
      CS5H: packs.CS5H.checkoutUrl,
      CS2K: packs.CS2K.checkoutUrl,
    });
  }
  expect(await post("verify", { sheets: [] })).toMatchObject({
    repairHint: expect.any(String),
    upgrade: { receiptLookup: expect.stringContaining("recover") },
  });
});
it("counts rejected calls once without a run", async () => {
  const spy = vi.spyOn(globalThis, "fetch").mockResolvedValue(new Response());
  const sheet = { name: "S", rows: [[1]] };
  for (const call of [
    toolCall("check_credit_balance", null),
    toolCall("compile_verified_xlsx", { sheets: [sheet, sheet] }),
  ]) {
    const r = await request("/mcp", call, crypto.randomUUID(), {
      "x-ops-telemetry-test": "1",
    });
    expect(r.error.data.upgrade.CS5H).toBe(packs.CS5H.checkoutUrl);
  }
  expect(
    spy.mock.calls.map(([, opts]) => JSON.parse(String(opts?.body)).stage),
  ).toEqual(["mcp_call", "mcp_call"]);
});
it("preserves legacy balances and only honors unclaimed historical keys on replay", async () => {
  const ledger = env.BILLING_LEDGER.getByName("history");
  await runInDurableObject(ledger, (_, state) => {
    state.storage.sql.exec(
      "INSERT INTO accounts VALUES('buyer',450); INSERT INTO claims VALUES('order:old','order'),('order:unused','order'),('used-key','buyer')",
    );
  });
  for (const [orderId, key] of [
    ["old", "used-key"],
    ["unused", "new-key"],
  ]) {
    expect(await ledger.paid(orderId, "CS5H", orderId)).toBe(false);
    expect(await ledger.redeem("buyer", { receipt: orderId })).toBeNull();
    await ledger.link(orderId, key);
  }
  expect(
    await ledger.redeem("buyer", { license: "used-key", pack: "CS5H" }),
  ).toBeNull();
  expect(await ledger.balance("buyer")).toBe(450);
  expect(
    await ledger.redeem("buyer", { license: "new-key", pack: "CS5H" }),
  ).toMatchObject({ creditsAdded: 500, creditsRemaining: 950 });
});

it("recognizes flat named tables and explicit single records without losing values", async () => {
  for (const args of [
    { sheets: { Sales: [0, false, "=A1+3"] } },
    { sheets: ['{"Sales":[[0,false,"=A1+3"]]}'] },
    { name: "Sales", records: { Qty: 0, Sold: false, Total: "=A2+3" } },
  ]) {
    const r = await request("/mcp", toolCall("verify_workbook_spec", args));
    const row = "records" in args ? 2 : 1;
    expect(JSON.parse(r.result.content[0].text).values).toMatchObject({
      ["Sales!A" + row]: 0,
      ["Sales!B" + row]: false,
      ["Sales!C" + row]: 3,
    });
  }
});

it("repairs invalid MCP sheets without run telemetry or billing", async () => {
  const spy = vi.spyOn(globalThis, "fetch").mockResolvedValue(new Response());
  const key = crypto.randomUUID();
  const invalid = [
    undefined,
    null,
    "bad",
    {},
    [],
    [null],
    ["Private"],
    [{ name: "S", rows: [] }],
    { name: ["Private"] },
    { sheets: ["Private"] },
    [{ spec: [1] }],
    [{ name: "S", cells: {} }],
    [{ Sales: { name: "Other", rows: [[1]] } }],
    ['{"Sales":{"constructor":[1]}}'],
    Array(33).fill({ Sales: [1] }),
  ];
  for (const sheets of invalid) {
    const r = await request(
      "/mcp",
      toolCall("compile_verified_xlsx", { sheets }),
      key,
      {
        "x-ops-telemetry-test": "1",
      },
    );
    expect(r.error?.code, JSON.stringify(sheets)).toBe(-32602);
    expect(r.error.data._meta.upgrade).toMatchObject({
      wiseB2bUrl: expect.stringContaining("Wise"),
      packs: [
        { id: "CS5H", priceUsd: 10, checkoutUrl: packs.CS5H.checkoutUrl },
        { id: "CS2K", priceUsd: 29, checkoutUrl: packs.CS2K.checkoutUrl },
      ],
    });
    expect(r.error.data.minimalValidExample.sheets).toHaveLength(1);
  }
  expect(spy).toHaveBeenCalledTimes(invalid.length);
  for (const [, init] of spy.mock.calls) {
    expect(JSON.parse(String(init?.body)).stage).toBe("mcp_call");
    expect(String(init?.body)).not.toContain("Private");
  }
  expect((await post("credits/balance", undefined, key)).creditsRemaining).toBe(
    0,
  );
});

const navigation = {
  "CF-Connecting-IP": "192.0.2.7",
  "User-Agent": "Mozilla/5.0 (Macintosh) AppleWebKit/605.1.15 Safari/605.1.15",
  "Sec-Fetch-Site": "same-origin",
  "Sec-Fetch-Mode": "navigate",
  "Sec-Fetch-Dest": "document",
  "Sec-Fetch-User": "?1",
};
const checkoutPaths = [
  "/checkout/CS5H",
  "/checkout/CS2K",
  "/api/checkout/CS5H",
  "/api/checkout/CS2K",
];
async function checkoutRequest(
  path: string,
  headers: Record<string, string>,
  method = "GET",
) {
  const ctx = createExecutionContext();
  const response = await worker.fetch(
    new Request(origin + path + "?email=private", {
      method,
      headers: {
        "x-ops-telemetry-test": "1",
        Referer: origin + "/private/workspace?key=secret",
        ...headers,
      },
    }),
    env,
    ctx,
  );
  await waitOnExecutionContext(ctx);
  expect(response.status).toBe(307);
  expect(response.headers.get("Cache-Control")).toBe("no-store");
  expect(response.headers.get("Referrer-Policy")).toBe("no-referrer");
  return response.headers.get("Set-Cookie");
}

it("redirects probes and fabricated referrers without counting or setting cookies", async () => {
  const spy = vi.spyOn(globalThis, "fetch").mockResolvedValue(new Response());
  for (const path of checkoutPaths) {
    expect(await checkoutRequest(path, navigation, "HEAD")).toBeNull();
    expect(await checkoutRequest(path, {})).toBeNull();
    const probes: Record<string, string>[] = [
      { Referer: "" },
      { Referer: "https://clearsheet.example.evil.test/" },
      { Referer: origin + "/?preview" },
      { "X-PiStack-Internal": "1" },
      { "CF-Connecting-IP": "" },
      { "Sec-Fetch-Site": "cross-site" },
      { "Sec-Fetch-Site": "same-site" },
      { "Sec-Fetch-Site": "none" },
      { "Sec-Fetch-Site": "" },
      { "Sec-Fetch-User": "" },
      { "Sec-Fetch-User": "?0" },
      { "Sec-Fetch-Mode": "cors" },
      { "Sec-Fetch-Dest": "iframe" },
      { "Sec-Purpose": "prefetch;prerender" },
      { Purpose: "preview" },
      { "X-Moz": "prefetch" },
      { "User-Agent": "curl/8" },
      { "User-Agent": "Mozilla/5.0 (compatible; Googlebot/2.1)" },
    ];
    for (const overrides of probes) {
      expect(
        await checkoutRequest(path, { ...navigation, ...overrides }),
      ).toBeNull();
    }
  }
  expect(spy).not.toHaveBeenCalled();
});

it.each(checkoutPaths)(
  "counts activated %s once across both packs and aliases",
  async (path) => {
    const spy = vi.spyOn(globalThis, "fetch").mockResolvedValue(new Response());
    const cookie = await checkoutRequest(path, navigation);
    expect(cookie).toBe(
      "__Host-clearsheet_checkout=1; Max-Age=30; Path=/; HttpOnly; Secure; SameSite=Lax",
    );
    for (const alias of checkoutPaths) {
      expect(
        await checkoutRequest(alias, {
          ...navigation,
          Cookie: "other=1; " + cookie!.split(";")[0],
        }),
      ).toBeNull();
    }
    await checkoutRequest("/checkout/29", navigation);
    expect(spy).toHaveBeenCalledTimes(1);
    const init = spy.mock.calls[0][1];
    expect(new Headers(init?.headers).has("Referer")).toBe(false);
    expect(JSON.parse(String(init?.body))).toEqual({
      app: "clearsheet-mcp",
      kind: "funnel",
      stage: "upgrade_click",
      ipHash: expect.stringMatching(/^[a-f0-9]{16}$/),
      route: path,
    });
    await checkoutRequest(path, {
      ...navigation,
      "Sec-Fetch-Site": "cross-site",
      Referer: "",
    });
    expect(spy).toHaveBeenCalledTimes(1);
  },
);

it.each(["CS5H", "CS2K"] as const)(
  "offers Wise when %s is unconfigured",
  async (id) => {
    const pack = packs[id];
    const original = pack.polarUrl;
    try {
      Object.assign(pack, { polarUrl: "" });
      const browser = await worker.fetch(
        new Request(origin + "/checkout/" + id),
        env,
        createExecutionContext(),
      );
      expect(browser.status).toBe(200);
      expect(browser.headers.get("content-type")).toContain("text/html");
      const html = await browser.text();
      expect(html).toContain("mailto:nitin@pistacks.com");
      expect(html).toContain("$" + pack.priceUsd);
      expect(html).toContain("/style.css");
      expect(await request("/api/checkout/" + id)).toMatchObject({
        status: 503,
        wiseB2bUrl: expect.stringContaining("Wise"),
      });
    } finally {
      Object.assign(pack, { polarUrl: original });
    }
  },
);

it("provides tracked upgrades on discovery and unknown tool errors", async () => {
  const unknown = await request("/mcp", toolCall("unknown", {}));
  expect(unknown.error.code).toBe(-32602);
  for (const item of [
    unknown.error.data,
    await request("/.well-known/mcp.json"),
    await request("/.well-known/mcp/server-card.json"),
  ]) {
    expect(item._meta.upgrade).toMatchObject({
      CS5H: packs.CS5H.checkoutUrl,
      CS2K: packs.CS2K.checkoutUrl,
      wiseB2bUrl: expect.stringContaining("Wise"),
    });
  }
});

it("rejects Polar validation redirects without forwarding the license", async () => {
  const spy = vi
    .spyOn(globalThis, "fetch")
    .mockResolvedValue(Response.redirect("https://example.com", 307));
  expect(
    await post("credits/redeem", { licenseKey: "CS5H-test" }),
  ).toMatchObject({ status: 503, error: "POLAR_UNAVAILABLE" });
  expect(spy.mock.calls[0][1]?.redirect).toBe("manual");
});

it("keeps worksheet values and references through MCP argument envelopes", async () => {
  const rows = [[0, false, "=A1+7"]];
  const records = [{ Qty: 0, Sold: false, Total: "=A2+7" }];
  for (const [args, row, name = "Sheet1"] of [
    [
      {
        arguments: {
          arguments: JSON.stringify({ worksheets: { Sales: rows } }),
        },
      },
      1,
      "Sales",
    ],
    [{ arguments: { input: { data: rows } } }, 1],
    [{ arguments: { rows: records[0] } }, 2],
    [{ data: records[0] }, 2],
    [{ name: "Sales", data: JSON.stringify(records[0]) }, 2, "Sales"],
    [{ sheets: JSON.stringify(rows) }, 1],
    [{ tabs: records }, 2],
    [rows, 1],
    [records, 2],
    [{ arguments: { sheets: { name: "Sales", rows } } }, 1, "Sales"],
  ] as const) {
    const r = await request("/mcp", toolCall("verify_workbook_spec", args));
    expect(r.error, JSON.stringify(args)).toBeUndefined();
    expect(JSON.parse(r.result.content[0].text).values).toMatchObject({
      [name + "!A" + row]: 0,
      [name + "!B" + row]: false,
      [name + "!C" + row]: 7,
    });
  }
  const chart = await request(
    "/mcp",
    toolCall("render_verified_svg_chart", {
      arguments: {
        type: "bar",
        range: "Sales!A1:B2",
        worksheets: {
          Sales: [
            ["Item", "Amount"],
            ["Tea", 7],
          ],
        },
      },
    }),
  );
  expect(chart.error).toBeUndefined();
  expect(JSON.parse(chart.result.content[0].text).svg).toContain("Amount");
});

it("rejects malformed workbook arguments without recording runs or charging", async () => {
  const spy = vi.spyOn(globalThis, "fetch").mockResolvedValue(new Response());
  const key = crypto.randomUUID();
  const sheet = { name: "S", rows: [[42]] };
  const invalid = [
    undefined,
    null,
    { arguments: null },
    { sheets: false },
    { data: { rows: null } },
    { name: "S", data: { sheets: false } },
    { sheets: { arguments: [[42]] } },
    { data: { sheets: null } },
    { data: { tabs: false } },
    { arguments: { worksheets: 1 } },
    { arguments: { sheets: "null" } },
    { arguments: { sheets: [sheet] }, tabs: [sheet] },
    { sheets: [sheet, { Qty: 3 }] },
    { sheets: [[42], false] },
    { sheets: [{ rows: null }] },
    { sheets: [{ formula: "=1" }] },
    { sheets: [{ arguments: [[42]] }] },
    { arguments: '{"tabs":[{"__proto__":7}]}' },
    { arguments: { data: '{"constructor":4}' } },
  ];
  for (const args of invalid) {
    const r = await request(
      "/mcp",
      toolCall("compile_verified_xlsx", args),
      key,
      {
        "x-ops-telemetry-test": "1",
      },
    );
    expect(r.error?.code, JSON.stringify(args)).toBe(-32602);
    expect(r.error.data.repairHint).toMatch(/sheets|workbook/);
    expect(r.error.data._meta.upgrade).toMatchObject({
      CS5H: packs.CS5H.checkoutUrl,
      CS2K: packs.CS2K.checkoutUrl,
    });
  }
  expect(spy).toHaveBeenCalledTimes(invalid.length);
  for (const [, init] of spy.mock.calls) {
    expect(JSON.parse(String(init?.body)).stage).toBe("mcp_call");
    expect(String(init?.body)).not.toContain("Private");
  }
  expect((await post("credits/balance", undefined, key)).creditsRemaining).toBe(
    0,
  );
});

it("keeps inferred record headers literal even if they resemble formulas", async () => {
  const r = await request(
    "/mcp",
    toolCall("verify_workbook_spec", {
      sheets: [{ "=1/0": 0, toString: false }],
    }),
  );
  expect(JSON.parse(r.result.content[0].text).values).toMatchObject({
    "Sheet1!A1": "=1/0",
    "Sheet1!A2": 0,
    "Sheet1!B2": false,
  });
});

it("accepts a single redundant sheets envelope without losing cells or metadata", async () => {
  const data = { sheets: sample.sheets };
  for (const sheets of [data, JSON.stringify(data)]) {
    const input = { ...sample, sheets };
    const rest = await post("verify", input);
    expect(rest).toMatchObject({ status: 200, ok: true, isSample: true });
    const rpc = await request("/mcp", toolCall("verify_workbook_spec", input));
    expect(JSON.parse(rpc.result.content[0].text).values).toEqual(rest.values);
  }
});

it("rejects empty sheets and ambiguous envelopes before charging on both transports", async () => {
  const key = crypto.randomUUID();
  for (const sheets of [
    [{ name: "Data", rows: [] }],
    [{ name: "Data", rows: [[]], cells: {} }],
    { sheets: sample.sheets, assertions: [] },
    JSON.stringify({ sheets: sample.sheets, extra: true }),
    { sheets: { sheets: sample.sheets } },
    { sheets: [{ Qty: 1 }] },
    { sheets: [{ rows: sample.sheets[0].rows }] },
  ]) {
    expect(await post("compile", { sheets }, key)).toMatchObject({
      status: 400,
      repairHint: expect.stringContaining("sheets"),
    });
    const rpc = await request(
      "/mcp",
      toolCall("compile_verified_xlsx", { sheets }),
      key,
    );
    expect(rpc.error).toMatchObject({
      code: -32602,
      data: { repairHint: expect.stringContaining("sheets") },
    });
  }
  expect((await post("credits/balance", undefined, key)).creditsRemaining).toBe(
    0,
  );
});

it("attributes the called alias and hashes the visitor on every funnel event", async () => {
  const spy = vi.spyOn(globalThis, "fetch").mockResolvedValue(new Response());
  const ip = "192.0.2.19";
  await request("/mcp", toolCall("verify_workbook_spec", {
    sheets: [{ name: "Private", rows: [[1]] }],
  }), undefined, {
    "x-ops-telemetry-test": "1",
    "User-Agent": "Cursor/1.2",
    "CF-Connecting-IP": ip,
  });
  const events = spy.mock.calls.map(([, init]) => JSON.parse(String(init?.body)));
  expect(events.find(e => e.stage === "mcp_call")).toMatchObject({
    client: "cursor",
    tool: "verify_workbook_spec",
    clientInfo: { name: "cursor" },
    toolName: "verify_workbook_spec",
  });
  expect(events).toHaveLength(3);
  expect(events[0].ipHash).toMatch(/^[a-f0-9]{16}$/);
  for (const event of events) expect(event.ipHash).toBe(events[0].ipHash);
  expect(JSON.stringify(events)).not.toContain(ip);
});

it("publishes usable sheets examples for workbook and range tools", async () => {
  const { tools } = (await request("/mcp", {
    id: 1, jsonrpc: "2.0", method: "tools/list",
  })).result;
  for (const tool of tools) {
    if (tool.name === "check_credit_balance") continue;
    const sheets = tool.inputSchema.properties.sheets;
    expect(sheets.examples[0]).toEqual([{ name: "Sheet1", rows: [[1]] }]);
    expect(sheets.description).toContain(JSON.stringify(sheets.examples[0]));
  }
});

it("labels MCP discovery without counting workbook runs", async () => {
  const spy = vi.spyOn(globalThis, "fetch").mockResolvedValue(new Response());
  for (const method of ["initialize", "ping", "tools/list", "resources/list", "prompts/list"]) {
    const { result } = await request(
      "/mcp",
      {
        jsonrpc: "2.0",
        id: 1,
        method,
        params: method === "initialize" ? { clientInfo: { name: "Cursor" } } : {},
      },
      undefined,
      { "x-ops-telemetry-test": "1" },
    );
    expect(result._meta.upgrade.defaultPack).toBe("CS5H");
    if (method === "tools/list") {
      for (const tool of result.tools)
        expect(tool.description).toMatch(/\$10 one-time.*checkout\/CS5H.*\$29.*checkout\/CS2K/);
    }
  }
  const events = spy.mock.calls.map(([, init]) => JSON.parse(String(init?.body)));
  expect(events.map(e => [e.stage, e.toolName, e.clientInfo.name])).toEqual([
    ["mcp_call", "initialize", "cursor"],
    ["mcp_call", "ping", "unknown"],
    ["mcp_call", "tools/list", "unknown"],
    ["mcp_call", "resources/list", "unknown"],
    ["mcp_call", "prompts/list", "unknown"],
  ]);
});

it("puts the one-time pack first in REST repair guidance", async () => {
  for (const input of [{ sheets: [] }, broken]) {
    const response = await post("verify", input);
    expect(response.repairHint).toMatch(/\$10 one-time.*checkout\/CS5H.*\$29.*checkout\/CS2K/);
    expect(response.upgrade.defaultPack).toBe("CS5H");
  }
});

it("accepts bare named sheet maps only with clear worksheet data", async () => {
  const input = { Sales: [[2]], Costs: { cells: { A1: "=Sales!A1*3" } } };
  for (const args of [input, JSON.stringify(input), { workbook: input }]) {
    const r = await request("/mcp", toolCall("verify_workbook_spec", args));
    expect(JSON.parse(r.result.content[0].text).values["Costs!A1"]).toBe(6);
  }
  for (const args of [{ Sales: [1] }, { ...input, extra: true }, { Sales: { name: "Other", rows: [[1]] } }]) {
    const r = await request("/mcp", toolCall("compile_verified_xlsx", args));
    expect(r.error.code).toBe(-32602);
  }
});

it("attributes only known tools and exact clients, never arbitrary headers", async () => {
  const spy = vi.spyOn(globalThis, "fetch").mockResolvedValue(new Response());
  for (const [name, client] of [
    ["check_credit_balance", "codex-mcp-client"],
    ["Private", "cursor@Private.example"],
  ]) {
    const call = toolCall(name, {});
    await request("/mcp", {
      ...call, params: { ...call.params, clientInfo: { name: client } },
    }, undefined, { "x-ops-telemetry-test": "1", "User-Agent": "Cursor/1 Private" });
  }
  expect(JSON.stringify(spy.mock.calls)).not.toContain("Private");
  expect(new Headers(spy.mock.calls[0][1]?.headers).get("User-Agent")).toBe("codex-mcp-client");
  expect(spy.mock.calls.map(([, init]) => JSON.parse(String(init?.body)))).toMatchObject([
    { toolName: "check_credit_balance", clientInfo: { name: "codex-mcp-client" } },
    { toolName: "unknown", clientInfo: { name: "unknown" } },
  ]);
});

it("keeps parse failures and notifications out of Ops", async () => {
  const spy = vi.spyOn(globalThis, "fetch").mockResolvedValue(new Response());
  for (const body of ["{", ...["tools/list", "tools/call", "notifications/initialized"].map(
    method => JSON.stringify({ jsonrpc: "2.0", method, params: { name: "check_credit_balance" } }),
  )]) {
    const ctx = createExecutionContext();
    const response = await worker.fetch(new Request(origin + "/mcp", {
      method: "POST", body,
      headers: { "content-type": "application/json", "x-ops-telemetry-test": "1" },
    }), env, ctx);
    await waitOnExecutionContext(ctx);
    expect(response.status).toBe(body === "{" ? 400 : 202);
  }
  expect(spy).not.toHaveBeenCalled();
});

it("never charges for inferred worksheets containing only metadata", async () => {
  const key = crypto.randomUUID();
  for (const options of [{ columns: ["Revenue"] }, { headers: ["Qty"], rows: [] }]) {
    const args = { options };
    expect((await post("compile", args, key)).status).toBe(400);
    const r = await request("/mcp", toolCall("compile_verified_xlsx", args), key);
    expect(r.error.code).toBe(-32602);
  }
  expect((await post("credits/balance", undefined, key)).creditsRemaining).toBe(0);
});

it("attributes rejected positional calls without reading arbitrary values", async () => {
  const spy = vi.spyOn(globalThis, "fetch").mockResolvedValue(new Response());
  const r = await request("/mcp", {
    jsonrpc: "2.0", id: 0, method: "tools/call", params: ["Private"],
  }, undefined, { "x-ops-telemetry-test": "1" });
  expect(r.error.code).toBe(-32602);
  expect(spy).toHaveBeenCalledTimes(1);
  expect(JSON.parse(String(spy.mock.calls[0][1]?.body))).toMatchObject({
    stage: "mcp_call", toolName: "unknown", clientInfo: { name: "unknown" },
  });
  expect(JSON.stringify(spy.mock.calls)).not.toContain("Private");
});

it("counts only same-origin browser attempts and completed custom downloads", async () => {
  const spy = vi.spyOn(globalThis, "fetch").mockResolvedValue(new Response());
  const key = crypto.randomUUID();
  const headers = {
    ...navigation, Referer: origin + "/", Origin: origin, "x-ops-telemetry-test": "1",
    "Sec-Fetch-Mode": "cors", "Sec-Fetch-Dest": "empty",
  };
  const custom = { sheets: [{ name: "Private", rows: [[5]] }] };
  const compile = (extra = {}) => request("/api/v1/compile", custom, key, { ...headers, ...extra });
  await compile();
  await fund(key);
  await compile();
  await request("/api/v1/compile", sample, key, headers);
  for (const extra of [
    { Referer: "https://other.example/" }, { "X-PiStack-Internal": "1" },
    { "CF-Connecting-IP": "" }, { "User-Agent": "Mozilla/5.0 HeadlessChrome" },
    { Referer: origin + "/?preview" }, { Purpose: "prefetch" },
  ]) await compile(extra);
  const events = spy.mock.calls.map(([, init]) => JSON.parse(String(init?.body)))
    .filter(e => e.stage?.startsWith("export"));
  expect(events.map(e => e.stage)).toEqual(["export_attempt", "export_attempt", "export"]);
  for (const e of events) expect(e.ipHash).toMatch(/^[a-f0-9]{16}$/);
});

it("ignores unused pre-paywall grants without a legacy purchase", async () => {
  const ledger = env.BILLING_LEDGER.getByName("unpaid");
  await runInDurableObject(ledger, (_, state) => {
    state.storage.sql.exec("INSERT INTO accounts VALUES('trial',99)");
  });
  expect(await ledger.balance("trial")).toBe(0);
  expect(await ledger.debit("trial")).toBeNull();
});
