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
const definitions = [
  [
    "compile_verified_xlsx",
    "compile",
    "Create an Excel workbook with cached results. Unmodified built-in samples are free. Other successful compiles cost one credit.",
    workbook,
  ],
  [
    "verify_spreadsheet_formulas",
    "verify",
    "Evaluate formulas, dependencies and assertions for free.",
    workbook,
  ],
  [
    "verify_workbook_spec",
    "verify",
    "Verify a workbook for free. Alias of verify_spreadsheet_formulas.",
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

export function normalizeWorkbookInput(
  input: unknown,
  action: Action = "verify",
) {
  if (action === "balance" || !plain(input)) return input;
  let book = input;
  if (action !== "chart" && !Object.hasOwn(book, "sheets")) {
    const keys = Object.keys(book);
    if (keys.length === 1 && (keys[0] === "spec" || keys[0] === "workbook")) {
      const nested = book[keys[0]];
      if (plain(nested) && Object.hasOwn(nested, "sheets")) book = nested;
    }
  }
  if (!Array.isArray(book.sheets)) return book;
  const sheets = book.sheets.map((sheet) => {
    if (!plain(sheet) || sheet.rows !== undefined || !Array.isArray(sheet.data))
      return sheet;
    const { data, ...rest } = sheet;
    return { ...rest, rows: data };
  });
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
      return error(-32602, "Invalid tool arguments: " + badInput(parsed.error));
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
