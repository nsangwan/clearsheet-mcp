import { afterEach, beforeEach, expect, it, vi } from "vitest";
import { env } from "cloudflare:workers";
import {
  createExecutionContext,
  waitOnExecutionContext,
} from "cloudflare:test";
import worker from "../src/index";
import { minimalWorkbookExample, minimalChartExample } from "../src/mcp";
import sample from "../public/sample.json";

const origin = "https://clearsheet.pistacks.com";
const api = "/api/price-feedback";
const verify = "/api/v1/verify";
const book = {
  sheets: [
    {
      name: "private",
      rows: [
        [
          "person@example.org",
          "+1 234 567 8888",
          "Bearer private",
          "password=secret",
          "=1/0",
          { value: 12345678, format: "currency" },
        ],
      ],
    },
  ],
};
const feedback = {
  email: "person@example.org",
  targetPrice: "$4",
  note: "Monthly",
};
const calls: Request[] = [];
beforeEach(() => {
  calls.length = 0;
  vi.spyOn(globalThis, "fetch").mockImplementation(async (input, init) => {
    const req = new Request(input, init);
    if (req.url.includes("/v1/evals/")) calls.push(req);
    return Response.json({ private: "upstream" }, { status: 202 });
  });
});
afterEach(() => {
  vi.restoreAllMocks();
});
async function send(
  path: string,
  data: unknown,
  headers: Record<string, string> = {},
  method = "POST",
  enabled = true,
) {
  const ctx = createExecutionContext();
  const req = new Request<unknown, IncomingRequestCfProperties>(origin + path, {
    method,
    headers: { "Content-Type": "application/json", ...headers },
    body: typeof data === "string" ? data : JSON.stringify(data),
  });
  const response = await worker.fetch(
    req,
    { ...env, OPS_EVAL_INGEST_TOKEN: enabled ? "test-only" : undefined },
    ctx,
  );
  await waitOnExecutionContext(ctx);
  return response;
}
it("forwards only price feedback and never returns upstream data", async () => {
  const res = await send(api, feedback);
  expect(res.status).toBe(202);
  expect(await res.json()).toEqual({ ok: true });
  expect(fetch).toHaveBeenCalledTimes(1);
  expect(calls[0].url).toBe("https://ops.pistacks.com/v1/evals/price-feedback");
  expect(calls[0].headers.get("Authorization")).toBe("Bearer test-only");
  expect(await calls[0].json()).toEqual({ ...feedback, app: "clearsheet-mcp" });
});
it("rejects invalid, oversized and non-POST feedback without telemetry", async () => {
  for (const method of ["GET", "HEAD", "OPTIONS", "PUT", "DELETE"])
    expect((await send(api, undefined, {}, method)).status).toBe(405);
  for (const invalid of [
    "",
    "{",
    {},
    null,
    [],
    { ...feedback, email: "bad" },
    { ...feedback, targetPrice: " " },
    { ...feedback, note: "a".repeat(1001) },
    { ...feedback, app: "other" },
  ])
    expect((await send(api, invalid)).status).toBe(400);
  expect((await send(api, "£".repeat(4097))).status).toBe(413);
  expect((await send(api, feedback, {}, "POST", false)).status).toBe(503);
  expect(fetch).not.toHaveBeenCalled();
});
it("exports only structural metrics for real REST and MCP audits", async () => {
  for (const path of [verify, "/mcp"]) {
    const input =
      path === verify
        ? book
        : {
            jsonrpc: "2.0",
            id: 1,
            method: "tools/call",
            params: { name: "verify_spreadsheet_formulas", arguments: book },
          };
    expect((await send(path + "?secret=private", input)).status).toBe(200);
    const call = calls.pop()!;
    expect(call.url).toBe("https://ops.pistacks.com/v1/evals/real-runs");
    expect(call.headers.get("Authorization")).toBe("Bearer test-only");
    const raw = await call.text();
    expect(raw.length).toBeLessThan(65536);
    expect(JSON.parse(raw)).toEqual({
      app: "clearsheet-mcp",
      runId: expect.any(String),
      route: path,
      inputPayload: {
        action: "verify",
        sheetCount: 1,
        cellCount: 6,
        populated: 6,
        formulaCount: 1,
        formats: { currency: 1 },
      },
      outputPayload: {
        errorCount: 1,
        rules: { "#DIV/0!": 1 },
        assertionCount: 0,
        failedAssertions: 0,
      },
    });
  }
});
it("skips samples, internal traffic, bots, malformed or empty runs and absent credentials", async () => {
  for (const query of ["qa=1", "internal=1", "preview=1", "sample=1"])
    await send(verify + "?" + query, book);
  for (const [key, value] of Object.entries({
    "X-PiStack-Internal": "1",
    "X-ClearSheet-Sample": "1",
    "Sec-Purpose": "prefetch",
    "User-Agent": "Googlebot",
    Referer: origin + "/?qa=1",
  }))
    await send(verify, book, { [key]: value });
  for (const input of [
    sample,
    {},
    "{",
    { sheets: [{ name: "blank", rows: [[null, " "]] }] },
  ])
    await send(verify, input);
  await send(verify, minimalWorkbookExample);
  await send("/api/v1/chart", minimalChartExample);
  await send("/api/v1/chart", {
    chart: sample.charts[0],
    sheets: sample.sheets,
  });
  expect((await send(verify, book, {}, "POST", false)).status).toBe(200);
  expect(calls).toHaveLength(0);
});
