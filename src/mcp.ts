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
export function badInput(e: unknown) {
  if (e instanceof z.ZodError)
    return e.issues
      .slice(0, 4)
      .map((i) => i.path.join(".") + " " + i.message.slice(0, 200))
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

function tryParseJson(value: unknown): unknown {
  if (typeof value !== "string") return value;
  const trimmed = value.trim();
  if (!trimmed.startsWith("{") && !trimmed.startsWith("[")) return value;
  try {
    return JSON.parse(trimmed);
  } catch {
    return value;
  }
}

function isSheetLike(value: unknown): value is Record<string, unknown> {
  if (!plain(value)) return false;
  return (
    Array.isArray(value.rows) ||
    Array.isArray(value.data) ||
    Array.isArray(value.values) ||
    plain(value.cells) ||
    Array.isArray(value.headers)
  );
}

function normalizeSheet(raw: unknown): unknown {
  const sheet = tryParseJson(raw);
  if (!plain(sheet)) return sheet;
  let next: Record<string, unknown> = sheet;
  if (typeof next.rows === "string") {
    const parsedRows = tryParseJson(next.rows);
    if (Array.isArray(parsedRows)) next = { ...next, rows: parsedRows };
  }
  if (typeof next.cells === "string") {
    const parsedCells = tryParseJson(next.cells);
    if (plain(parsedCells)) next = { ...next, cells: parsedCells };
  }
  if (next.rows === undefined && Array.isArray(next.data)) {
    const { data, ...rest } = next;
    next = { ...rest, rows: data };
  } else if (next.rows === undefined && Array.isArray(next.values)) {
    const { values, ...rest } = next;
    next = { ...rest, rows: values };
  }
  if (Array.isArray(next.headers)) {
    const { headers, ...rest } = next;
    if (Array.isArray(rest.rows)) {
      next = {
        ...rest,
        header: rest.header ?? true,
        rows: [headers, ...rest.rows],
      };
    } else if (rest.rows === undefined && rest.cells === undefined) {
      next = {
        ...rest,
        header: rest.header ?? true,
        rows: [headers],
      };
    }
  }
  return next;
}

const workbookTopKeys = new Set(["asOf", "charts", "report", "assertions"]);

export function normalizeWorkbookInput(
  input: unknown,
  action: Action = "verify",
) {
  if (action === "balance") return input;
  const top = tryParseJson(input);
  if (!plain(top)) return top;
  let book: Record<string, unknown> = top;
  if (action !== "chart" && !Object.hasOwn(book, "sheets")) {
    const keys = Object.keys(book);
    if (keys.length === 1 && (keys[0] === "spec" || keys[0] === "workbook")) {
      const nested = tryParseJson(book[keys[0]]);
      if (plain(nested) && Object.hasOwn(nested, "sheets")) book = nested;
    } else if (
      Object.hasOwn(book, "worksheets") &&
      (Array.isArray(book.worksheets) || typeof book.worksheets === "string")
    ) {
      const { worksheets, ...rest } = book;
      book = { ...rest, sheets: worksheets };
    } else if (typeof book.name === "string" && isSheetLike(book)) {
      const wb: Record<string, unknown> = {};
      const singleSheet: Record<string, unknown> = {};
      for (const [k, v] of Object.entries(book)) {
        if (workbookTopKeys.has(k)) wb[k] = v;
        else singleSheet[k] = v;
      }
      book = { ...wb, sheets: [singleSheet] };
    }
  }
  let rawSheets: unknown = book.sheets;
  if (typeof rawSheets === "string") {
    const parsedSheets = tryParseJson(rawSheets);
    if (Array.isArray(parsedSheets) || plain(parsedSheets))
      rawSheets = parsedSheets;
  }
  if (plain(rawSheets)) {
    if (typeof rawSheets.name === "string" && isSheetLike(rawSheets)) {
      rawSheets = [rawSheets];
    } else {
      const entries = Object.entries(rawSheets);
      if (
        entries.length > 0 &&
        entries.every(
          ([, v]) =>
            (Array.isArray(v) && (v.length === 0 || Array.isArray(v[0]))) ||
            isSheetLike(v),
        )
      ) {
        rawSheets = entries.map(([name, val]) =>
          Array.isArray(val) ? { name, rows: val } : { name, ...(val as Record<string, unknown>) },
        );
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
      onFriction?.(
        "/mcp::arg:" + inputRule(parsed.error),
        parsed.error.issues[0].code,
      );
      const hint =
        tool[1] === "compile" || tool[1] === "verify"
          ? " Example: " + workbookExample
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
    onFriction?.("/mcp::input_error", inputRule(e));
    return error(-32602, message);
  }
}
