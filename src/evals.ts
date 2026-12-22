import { z } from "zod";
import { OPS_APP } from "./opsTelemetry";
import type { Verified } from "./engine/evaluator";
import type { Spec, Cell, Value } from "./engine/spec";
import type { Action, chartInput } from "./mcp";

declare global {
  interface Env {
    OPS_EVAL_INGEST_TOKEN?: string;
  }
}

function post(token: string, endpoint: string, body: string) {
  return fetch("https://ops.pistacks.com/v1/evals/" + endpoint, {
    method: "POST",
    redirect: "manual",
    headers: {
      Authorization: "Bearer " + token,
      "Content-Type": "application/json",
    },
    body,
  });
}

const feedback = z.strictObject({
  email: z.string().trim().max(254).pipe(z.email()),
  targetPrice: z.string().trim().min(1).max(120),
  note: z.string().trim().max(1000).optional(),
});

export async function sendFeedback(raw: Uint8Array, token?: string) {
  let parsed;
  try {
    parsed = feedback.safeParse(
      JSON.parse(
        new TextDecoder("utf-8", { fatal: true, ignoreBOM: false }).decode(raw),
      ),
    );
  } catch {
    return 400;
  }
  if (!parsed.success) return 400;
  if (!token) return 503;
  try {
    const res = await post(
      token,
      "price-feedback",
      JSON.stringify({ app: OPS_APP, ...parsed.data }),
    );
    return res.ok ? 202 : res.status === 429 ? 429 : 502;
  } catch {
    return 502;
  }
}

export const formulaCodes = new Set([
  "#DIV/0!",
  "#N/A",
  "#NAME?",
  "#NUM!",
  "#REF!",
  "#VALUE!",
  "CS_CIRCULAR_REF",
]);

function excluded(request: Request) {
  const { headers } = request;
  const url = new URL(request.url);
  if (
    url.origin !== "https://clearsheet.pistacks.com" ||
    [
      "X-PiStack-Internal",
      "X-ClearSheet-Sample",
      "X-PiStack-QA",
      "X-Preview",
    ].some((h) => headers.has(h)) ||
    /bot|crawl|pistackverifier|gtmetrix|curl|wget|python-urllib|spider|preview|headless|lighthouse|slurp|facebookexternalhit|monitor|uptime|phantomjs|playwright/i.test(
      headers.get("User-Agent") ?? "",
    ) ||
    ["Purpose", "Sec-Purpose", "X-Purpose", "X-Moz"].some((h) =>
      /preview|prefetch|prerender/i.test(headers.get(h) ?? ""),
    )
  )
    return true;
  const ref = headers.get("Referer");
  return [url, ...(ref ? [new URL(ref)] : [])].some((u) =>
    ["internal", "qa", "preview", "sample", "replay"].some((k) =>
      u.searchParams.has(k),
    ),
  );
}

// Only consume schema-validated input after the operation has completed.
export async function capture(
  request: Request,
  token: string,
  action: Exclude<Action, "balance">,
  input: Spec | z.infer<typeof chartInput>,
  v?: Verified["verification"],
) {
  if (excluded(request)) return;
  const chart = "chart" in input ? input.chart : undefined;
  const formats: Record<string, number> = {};
  let populated = 0;
  function count(cell: Cell | Value) {
    if (cell && typeof cell === "object") {
      if (cell.format) formats[cell.format] = (formats[cell.format] ?? 0) + 1;
      cell = cell.formula ?? cell.value ?? null;
    }
    if (cell != null && String(cell).trim()) populated++;
  }
  for (const sheet of input.sheets ?? []) {
    for (const row of sheet.rows ?? []) row.forEach(count);
    Object.values(sheet.cells ?? {}).forEach(count);
  }
  if (!populated && !chart?.series?.length) return;
  const rules: Record<string, number> = {};
  for (const { code } of v?.errors ?? []) {
    const rule = formulaCodes.has(code) ? code : "formula_error";
    rules[rule] = (rules[rule] ?? 0) + 1;
  }
  const body = JSON.stringify({
    app: OPS_APP,
    runId: crypto.randomUUID(),
    route: new URL(request.url).pathname,
    inputPayload: {
      action,
      sheetCount: v?.sheetCount ?? 0,
      cellCount: v?.cellCount ?? 0,
      populated,
      formulaCount: v?.formulaCount ?? 0,
      formats,
      chartType: chart?.type,
      seriesCount: chart?.series?.length,
    },
    outputPayload: {
      errorCount: v?.errors.length ?? 0,
      rules,
      assertionCount: v?.assertions.length ?? 0,
      failedAssertions: v?.assertions.filter((a) => !a.passed).length ?? 0,
    },
  });
  if (new TextEncoder().encode(body).length < 65536)
    await post(token, "real-runs", body);
}
