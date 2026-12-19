import { z } from "zod";
import { workbook, chart, InputError } from "./engine/spec";
import { Fault } from "./engine/parser";
import server from "../server.json";
export const chartInput = z.strictObject({
  chart,
  sheets: workbook.shape.sheets
    .optional()
    .describe("Worksheets for range data"),
  asOf: workbook.shape.asOf,
  assertions: workbook.shape.assertions,
});
const workbookExample =
  '{"sheets":[{"name":"Sheet1","rows":[["Item","Amount"],["Tea",10],["Total","=SUM(B2:B2)"]]}]}';
const chartExample =
  '{"chart":{"type":"bar","labels":["Q1","Q2"],"series":[{"name":"Revenue","values":[10,20]}]}}';
const definitions = [
  [
    "compile_verified_xlsx",
    "compile",
    "Create an Excel workbook with cached results. Pass " +
      workbookExample +
      ". Unmodified built-in samples are free. Other successful compiles cost one credit (100 free credits included).",
    workbook,
  ],
  [
    "verify_spreadsheet_formulas",
    "verify",
    "Evaluate formulas, dependencies and assertions for free. Pass " +
      workbookExample +
      ".",
    workbook,
  ],
  [
    "verify_workbook_spec",
    "verify",
    "Verify a workbook for free. Alias of verify_spreadsheet_formulas. Pass " +
      workbookExample +
      ".",
    workbook,
  ],
  [
    "render_verified_svg_chart",
    "chart",
    "Render an SVG from explicit data or a verified workbook range for free.",
    chartInput,
  ],
  [
    "check_credit_balance",
    "balance",
    "Read remaining credits for the caller.",
    z.strictObject({}),
  ],
] as const;
export type Action = (typeof definitions)[number][1];
export const tools = definitions.map(([name, action, description, schema]) => {
  const inputSchema = z.toJSONSchema(schema, { target: "draft-7" });
  function describe(v: unknown) {
    if (!v || typeof v !== "object") return;
    const obj = v as Record<string, unknown>;
    if (typeof obj.type === "string" && !obj.description)
      obj.description = obj.type;
    Object.values(obj).forEach(describe);
  }
  describe(inputSchema);
  return {
    name,
    description,
    inputSchema,
    annotations: {
      readOnlyHint: action !== "compile",
      destructiveHint: false,
      idempotentHint: action !== "compile",
      openWorldHint: false,
    },
  };
});
export const manifest = { ...server, tools };
export const serverCard = {
  serverInfo: {
    name: server.name,
    title: server.title,
    version: server.version,
    description: server.description,
    websiteUrl: server.websiteUrl,
    icons: server.icons,
  },
  transport: {
    type: server.remotes[0].type,
    endpoint: server.remotes[0].url,
  },
  capabilities: { tools: {} },
  tools,
};
function extractCustomMessage(issue: z.core.$ZodIssue): string | null {
  if (issue.code === "custom") return issue.message;
  if (issue.code === "invalid_union" && Array.isArray(issue.errors)) {
    for (const branch of issue.errors) {
      for (const nested of branch) {
        if (nested.code === "custom") return nested.message;
      }
    }
  }
  return null;
}

function frictionDetail(issue: z.core.$ZodIssue): string {
  return extractCustomMessage(issue) ?? issue.code;
}

export function badInput(e: unknown) {
  if (e instanceof z.ZodError)
    return e.issues
      .slice(0, 4)
      .map(
        (i) =>
          (i.path.length ? i.path.join(".") + " " : "") +
          (extractCustomMessage(i) ?? i.message).slice(0, 200),
      )
      .join(", ");
  if (e instanceof Fault || e instanceof InputError) return e.message;
  if (e instanceof SyntaxError) return "Invalid JSON";
  throw e;
}
function plain(value: unknown): value is Record<string, unknown> {
  if (!value || typeof value !== "object") return false;
  const proto = Object.getPrototypeOf(value);
  return proto === Object.prototype || proto === null;
}

const cellAddrRe = /^[a-zA-Z]{1,3}[1-9]\d{0,6}$/;

function tryParseJson(value: unknown): unknown {
  if (typeof value !== "string") return value;
  const trimmed = value.trim();
  if (
    trimmed.length > 512_000 ||
    (!trimmed.startsWith("{") && !trimmed.startsWith("["))
  )
    return value;
  try {
    return JSON.parse(trimmed);
  } catch {
    return value;
  }
}

function parseArray(value: unknown): unknown[] | null {
  const parsed = tryParseJson(value);
  return Array.isArray(parsed) ? parsed : null;
}

function parsePlain(value: unknown): Record<string, unknown> | null {
  const parsed = tryParseJson(value);
  return plain(parsed) ? parsed : null;
}

function isCellMap(value: unknown): value is Record<string, unknown> {
  if (!plain(value)) return false;
  const keys = Object.keys(value);
  return keys.length > 0 && keys.every((k) => cellAddrRe.test(k));
}

function isSheetLike(value: unknown): value is Record<string, unknown> {
  if (!plain(value)) return false;
  const parsedCells = tryParseJson(value.cells);
  return (
    parseArray(value.rows) !== null ||
    parseArray(value.data) !== null ||
    parseArray(value.values) !== null ||
    parseArray(value.records) !== null ||
    plain(parsedCells) ||
    Array.isArray(parsedCells) ||
    parseArray(value.headers) !== null ||
    parseArray(value.columns) !== null ||
    parseArray(value.fields) !== null
  );
}

function normalizeCellsArray(raw: unknown[]): Record<string, unknown> | null {
  if (raw.length === 0) return null;
  const out: Record<string, unknown> = Object.create(null);
  for (const item of raw) {
    if (!plain(item)) return null;
    const addrKeys = ["cell", "ref", "address"].filter((k) =>
      Object.hasOwn(item, k),
    );
    if (addrKeys.length !== 1) return null;
    const addrKey = addrKeys[0];
    const addr = item[addrKey];
    if (typeof addr !== "string" || addr.length === 0 || addr === "__proto__")
      return null;
    if (Object.hasOwn(out, addr)) return null;
    const { [addrKey]: _, ...cellRest } = item;
    out[addr] = cellRest;
  }
  return out;
}

function normalizeRowObjects(
  rows: unknown[],
  explicitHeaders?: unknown[],
): unknown[][] | null {
  if (rows.length === 0 || !rows.every((r) => plain(r))) return null;
  const records = rows as Record<string, unknown>[];
  const keys: string[] = [];
  const seen = new Set<string>();
  if (explicitHeaders !== undefined) {
    if (
      !Array.isArray(explicitHeaders) ||
      explicitHeaders.length === 0 ||
      !explicitHeaders.every((h) => typeof h === "string")
    ) {
      return null;
    }
    for (const h of explicitHeaders as string[]) {
      if (!seen.has(h)) {
        seen.add(h);
        keys.push(h);
      }
    }
  }
  for (const rec of records) {
    for (const k of Object.keys(rec)) {
      if (!seen.has(k)) {
        seen.add(k);
        keys.push(k);
      }
    }
  }
  if (keys.length === 0) return null;
  const table: unknown[][] = [keys];
  for (const rec of records) {
    table.push(keys.map((k) => (Object.hasOwn(rec, k) ? rec[k] : null)));
  }
  return table;
}

function normalizeSheet(raw: unknown): unknown {
  const sheet = tryParseJson(raw);
  if (!plain(sheet)) return sheet;
  let next: Record<string, unknown> = sheet;
  if (next.name === undefined) {
    const nameAliases = (["sheetName", "sheet_name", "title"] as const).filter(
      (k) => Object.hasOwn(next, k),
    );
    if (nameAliases.length === 1) {
      const alias = nameAliases[0];
      if (typeof next[alias] === "string") {
        const { [alias]: aliasValue, ...rest } = next;
        next = { ...rest, name: aliasValue };
      }
    }
  }
  if (typeof next.rows === "string") {
    const parsedRows = parseArray(next.rows);
    if (parsedRows) next = { ...next, rows: parsedRows };
  }
  if (typeof next.cells === "string") {
    const parsedCells = tryParseJson(next.cells);
    if (plain(parsedCells) || Array.isArray(parsedCells)) {
      next = { ...next, cells: parsedCells };
    }
  }
  if (Array.isArray(next.cells)) {
    const cellMap = normalizeCellsArray(next.cells);
    if (cellMap) next = { ...next, cells: cellMap };
  }
  if (next.rows === undefined) {
    const rowAliases = (["data", "values", "records"] as const).filter((k) =>
      Object.hasOwn(next, k),
    );
    if (rowAliases.length === 1) {
      const alias = rowAliases[0];
      const parsed = parseArray(next[alias]);
      if (parsed !== null) {
        const { [alias]: _, ...rest } = next;
        next = { ...rest, rows: parsed };
      }
    }
  }
  const headerKeys = (["headers", "columns", "fields"] as const).filter((k) =>
    Object.hasOwn(next, k),
  );
  const headerKey = headerKeys.length === 1 ? headerKeys[0] : null;
  const parsedHeaders = headerKey ? parseArray(next[headerKey]) : null;
  let headersConsumed = false;
  if (Array.isArray(next.rows) && next.rows.length > 0 && plain(next.rows[0])) {
    const table = normalizeRowObjects(next.rows, parsedHeaders ?? undefined);
    if (table) {
      if (headerKey && parsedHeaders !== null) {
        const { [headerKey]: _, ...rest } = next;
        next = { ...rest, header: rest.header ?? true, rows: table };
        headersConsumed = true;
      } else {
        next = { ...next, header: next.header ?? true, rows: table };
      }
    }
  }
  if (!headersConsumed && headerKey && parsedHeaders !== null) {
    const { [headerKey]: _, ...rest } = next;
    if (Array.isArray(rest.rows)) {
      next = {
        ...rest,
        header: rest.header ?? true,
        rows: [parsedHeaders, ...rest.rows],
      };
    } else if (rest.rows === undefined && rest.cells === undefined) {
      next = {
        ...rest,
        header: rest.header ?? true,
        rows: [parsedHeaders],
      };
    }
  }
  return next;
}

const workbookTopKeys = new Set(["asOf", "charts", "report", "assertions"]);
const chartTopKeys = new Set(["sheets", "asOf", "assertions"]);

export function normalizeWorkbookInput(
  input: unknown,
  action: Action = "verify",
) {
  if (action === "balance") return input;
  const top = tryParseJson(input);
  if (
    action !== "chart" &&
    Array.isArray(top) &&
    top.length > 0 &&
    top.every((item) => {
      const parsed = tryParseJson(item);
      return (
        isSheetLike(parsed) ||
        (plain(parsed) &&
          (typeof parsed.name === "string" ||
            typeof parsed.sheetName === "string" ||
            typeof parsed.sheet_name === "string" ||
            typeof parsed.title === "string"))
      );
    })
  ) {
    return { sheets: top.map(normalizeSheet) };
  }
  if (!plain(top)) return top;
  let book: Record<string, unknown> = top;
  if (action === "chart") {
    if (typeof book.chart === "string") {
      const parsedChart = parsePlain(book.chart);
      if (parsedChart) book = { ...book, chart: parsedChart };
    } else if (!Object.hasOwn(book, "chart") && typeof book.type === "string") {
      const topLevel: Record<string, unknown> = Object.create(null);
      const chartObj: Record<string, unknown> = Object.create(null);
      for (const [k, v] of Object.entries(book)) {
        if (chartTopKeys.has(k)) topLevel[k] = v;
        else chartObj[k] = v;
      }
      book = { ...topLevel, chart: chartObj };
    }
  } else if (!Object.hasOwn(book, "sheets")) {
    const keys = Object.keys(book);
    if (keys.length === 1 && (keys[0] === "spec" || keys[0] === "workbook")) {
      const nested = tryParseJson(book[keys[0]]);
      if (
        plain(nested) &&
        (Object.hasOwn(nested, "sheets") ||
          Object.hasOwn(nested, "worksheets") ||
          Object.hasOwn(nested, "sheet") ||
          isSheetLike(nested))
      ) {
        book = nested;
      }
    }
    if (!Object.hasOwn(book, "sheets")) {
      const sheetAliases = (["worksheets", "sheet"] as const).filter((k) =>
        Object.hasOwn(book, k),
      );
      if (
        sheetAliases.length === 1 &&
        (Array.isArray(book[sheetAliases[0]]) ||
          typeof book[sheetAliases[0]] === "string" ||
          plain(book[sheetAliases[0]]))
      ) {
        const alias = sheetAliases[0];
        const { [alias]: aliasValue, ...rest } = book;
        book = { ...rest, sheets: aliasValue };
      } else if (sheetAliases.length === 0 && isSheetLike(book)) {
        const wb: Record<string, unknown> = Object.create(null);
        const singleSheet: Record<string, unknown> = Object.create(null);
        for (const [k, v] of Object.entries(book)) {
          if (workbookTopKeys.has(k)) wb[k] = v;
          else singleSheet[k] = v;
        }
        if (
          !Object.hasOwn(singleSheet, "name") &&
          !Object.hasOwn(singleSheet, "sheetName") &&
          !Object.hasOwn(singleSheet, "sheet_name") &&
          !Object.hasOwn(singleSheet, "title")
        ) {
          singleSheet.name = "Sheet1";
        }
        book = { ...wb, sheets: [singleSheet] };
      }
    }
  }
  let rawSheets: unknown = book.sheets;
  if (typeof rawSheets === "string") {
    const parsedSheets = tryParseJson(rawSheets);
    if (Array.isArray(parsedSheets) || plain(parsedSheets))
      rawSheets = parsedSheets;
  }
  if (plain(rawSheets)) {
    if (isSheetLike(rawSheets)) {
      rawSheets = [rawSheets];
    } else {
      const entries = Object.entries(rawSheets);
      if (
        entries.length > 0 &&
        entries.every(([, v]) => {
          const parsed = tryParseJson(v);
          return (
            (Array.isArray(parsed) &&
              (parsed.length === 0 ||
                Array.isArray(parsed[0]) ||
                plain(parsed[0]))) ||
            isSheetLike(parsed) ||
            isCellMap(parsed)
          );
        })
      ) {
        rawSheets = entries.map(([name, val]) => {
          const parsed = tryParseJson(val);
          if (Array.isArray(parsed)) return { name, rows: parsed };
          if (isSheetLike(parsed))
            return { name, ...(parsed as Record<string, unknown>) };
          return { name, cells: parsed };
        });
      }
    }
  }
  if (!Array.isArray(rawSheets)) return book;
  const sheets = rawSheets.map(normalizeSheet);
  return { ...book, sheets };
}

export function inputRule(e: unknown) {
  if (!(e instanceof z.ZodError)) return "input_error";
  const issue = e.issues[0];
  // Sparse cell keys are caller-controlled, even when they fail validation.
  const cells = issue.path.indexOf("cells");
  const path = cells < 0 ? issue.path : issue.path.slice(0, cells + 1);
  return path.join(".") || issue.code;
}

export const supported = [
  "2025-11-25",
  "2025-06-18",
  "2025-03-26",
  "2024-11-05",
];
export async function rpc(
  body: unknown,
  run: (action: Action, input: unknown) => Promise<{ ok: boolean }>,
  onFriction?: (rule: string, detail: string) => void,
) {
  const r = z
    .object({
      jsonrpc: z.literal("2.0"),
      id: z.union([z.number(), z.string()]).optional(),
      method: z.string(),
      params: z.record(z.string(), z.unknown()).optional(),
    })
    .safeParse(body);
  const base = { jsonrpc: "2.0", id: r.data?.id ?? null };
  const error = (code: number, message: string) =>
    Response.json({ ...base, error: { code, message } });
  const send = (result: unknown) => Response.json({ ...base, result });
  if (!r.success) return error(-32600, "Invalid request");
  const { id, method, params = {} } = r.data;
  if (id === undefined) return new Response(null, { status: 202 });
  if (method === "initialize") {
    return send({
      protocolVersion:
        supported.find((v) => v === params.protocolVersion) ?? supported[0],
      capabilities: { tools: {} },
      serverInfo: {
        name: "clearsheet-mcp",
        version: server.version,
        icons: server.icons,
      },
    });
  }
  if (method === "ping") return send({});
  if (method === "tools/list") return send({ tools });
  if (method !== "tools/call") return error(-32601, "Method not found");
  const tool = definitions.find((t) => t[0] === params.name);
  if (!tool) return error(-32602, "Unknown tool");
  try {
    const input = normalizeWorkbookInput(params.arguments ?? {}, tool[1]);
    const parsed = tool[3].safeParse(input);
    if (!parsed.success) {
      const issue = parsed.error.issues[0];
      onFriction?.("arg:" + inputRule(parsed.error), frictionDetail(issue));
      const hint =
        tool[1] === "compile" || tool[1] === "verify"
          ? " Example: " + workbookExample
          : tool[1] === "chart"
            ? " Example: " + chartExample
            : "";
      return error(
        -32602,
        "Invalid tool arguments: " + badInput(parsed.error) + hint,
      );
    }
    const result = await run(tool[1], input);
    return send({
      content: [{ type: "text", text: JSON.stringify(result) }],
      isError: !result.ok,
    });
  } catch (e) {
    const message = badInput(e);
    onFriction?.("input_error", inputRule(e));
    return error(-32602, message);
  }
}
