import { z } from "zod";
import { workbook, chart, InputError } from "./engine/spec";
import { Fault } from "./engine/parser";
import { packs, publicPacks } from "./billing/polar";
import server from "../server.json";
export const chartInput = z.strictObject({
  chart,
  sheets: workbook.shape.sheets
    .optional()
    .describe("Worksheets for range data"),
  asOf: workbook.shape.asOf,
  assertions: workbook.shape.assertions,
});
export const minimalWorkbookExample = {
  sheets: [
    {
      name: "Sheet1",
      rows: [
        ["Item", "Amount"],
        ["Tea", 10],
        ["Total", "=SUM(B2:B2)"],
      ],
    },
  ],
};
export const minimalChartExample = {
  chart: {
    type: "bar",
    labels: ["Q1", "Q2"],
    series: [{ name: "Revenue", values: [10, 20] }],
  },
};
const workbookExample = JSON.stringify(minimalWorkbookExample);
const chartExample = JSON.stringify(minimalChartExample);
const upgradeSummary =
  " Upgrade credits (100 free included): $10 one-time (500 credits, CS5H) " +
  packs.CS5H.checkoutUrl +
  " (Polar: " +
  packs.CS5H.polarUrl +
  ")" +
  " | $29 (2,000 credits, CS2K) " +
  packs.CS2K.checkoutUrl;
export const upgradeInfo = {
  webUrl: server.websiteUrl + "/#credits",
  redeemEndpoint: server.websiteUrl + "/api/v1/credits/redeem",
  receiptLookup: server.websiteUrl + "/api/v1/credits/recover",
  recovery:
    "POST orderId and email as JSON with Authorization: Bearer <private workspace key>. Use the same key for compiles.",
  wiseB2bUrl:
    "mailto:nitin@pistacks.com?subject=ClearSheet%20Wise%20B2B%20invoice&body=Company%3A%20%0ABilling%20email%3A%20%0ACredit%20pack%3A%20",
  compileCostCredits: 1,
  verifyCostCredits: 0,
  chartCostCredits: 0,
  sampleCompileCostCredits: 0,
  freeCredits: 100,
  defaultPack: "CS5H",
  packs: publicPacks,
  CS5H: packs.CS5H.checkoutUrl,
  CS2K: packs.CS2K.checkoutUrl,
};
export const upgradeLinks =
  upgradeSummary + " | Wise B2B invoice: " + upgradeInfo.wiseB2bUrl;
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
  const sheets = inputSchema.properties?.sheets;
  if (sheets && typeof sheets === "object") {
    const example = [{ name: "Sheet1", rows: [[1]] }];
    sheets.description = `Non-empty array of sheet objects with a name and either rows (2D array) or cells (A1 map). Example: ${JSON.stringify(example)}`;
    sheets.examples = [example];
  }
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
    description: description + upgradeLinks,
    inputSchema,
    annotations: {
      readOnlyHint: action !== "compile",
      destructiveHint: false,
      idempotentHint: action !== "compile",
      openWorldHint: false,
    },
  };
});
export const manifest = { ...server, tools, _meta: { upgrade: upgradeInfo } };
export const serverCard = {
  _meta: { upgrade: upgradeInfo },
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
const FORBIDDEN_KEYS = new Set(["__proto__", "constructor", "prototype"]);
const MAX_JSON_PARSE_BYTES = 512_000;
const MAX_NORMALIZE_DEPTH = 16;
const MAX_WRAPPER_UNWRAP_DEPTH = 4;
const MAX_NORMALIZE_NODES = 100_000;
const MAX_JSON_UNWRAP_PASSES = 2;

const WRAPPER_KEYS = new Set([
  "spec",
  "workbook",
  "input",
  "data",
  "payload",
  "arguments",
]);
const SHEET_ALIASES = ["worksheets", "sheet", "tabs", "tables"] as const;
const SHEET_NAME_ALIASES = ["sheetName", "sheet_name", "title"] as const;
const KNOWN_SHEET_KEYS = new Set([
  "name",
  ...SHEET_NAME_ALIASES,
  "rows",
  "data",
  "values",
  "records",
  "cells",
  "headers",
  "columns",
  "fields",
  "columnWidths",
  "header",
  "autoFilter",
]);

function assertSafeTree(value: unknown): void {
  let nodes = 0;
  const stack: [unknown, number][] = [[value, 0]];
  while (stack.length > 0) {
    const [curr, depth] = stack.pop()!;
    if (curr === null || typeof curr !== "object") continue;
    if (depth > MAX_NORMALIZE_DEPTH) {
      throw new InputError("Input nesting exceeds maximum depth");
    }
    nodes += 1;
    if (nodes > MAX_NORMALIZE_NODES) {
      throw new InputError("Input exceeds maximum structure size");
    }
    if (Array.isArray(curr)) {
      for (let i = 0; i < curr.length; i++) {
        const item = curr[i];
        if (item !== null && typeof item === "object") {
          stack.push([item, depth + 1]);
        }
      }
    } else if (plain(curr)) {
      for (const key of Object.keys(curr)) {
        if (FORBIDDEN_KEYS.has(key)) {
          throw new InputError("Forbidden key in input: " + key);
        }
        const child = curr[key];
        if (child !== null && typeof child === "object") {
          stack.push([child, depth + 1]);
        }
      }
    }
  }
}

function tryParseJson(value: unknown): unknown {
  if (typeof value !== "string") return value;
  let curr: unknown = value;
  for (let pass = 0; pass < MAX_JSON_UNWRAP_PASSES; pass++) {
    if (typeof curr !== "string") break;
    const trimmed = curr.trim();
    if (trimmed.length === 0) return value;
    const first = trimmed[0];
    if (first !== "{" && first !== "[" && first !== '"') return value;
    if (trimmed.length > MAX_JSON_PARSE_BYTES) {
      throw new InputError("JSON string exceeds 512 KB limit");
    }
    try {
      const parsed = JSON.parse(trimmed);
      if (parsed !== null && typeof parsed === "object") {
        assertSafeTree(parsed);
        return parsed;
      }
      if (typeof parsed === "string") {
        curr = parsed;
        continue;
      }
      return value;
    } catch (e) {
      if (e instanceof InputError) throw e;
      return value;
    }
  }
  return value;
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
    if (typeof addr !== "string" || addr.length === 0) return null;
    if (FORBIDDEN_KEYS.has(addr)) {
      throw new InputError("Forbidden key in input: " + addr);
    }
    if (Object.hasOwn(out, addr)) return null;
    const { [addrKey]: _, ...cellRest } = item;
    out[addr] = cellRest;
  }
  return out;
}

function isScalar(value: unknown): boolean {
  return (
    value === null || ["string", "number", "boolean"].includes(typeof value)
  );
}

function parseRows(value: unknown): unknown[] | null {
  const parsed = tryParseJson(value);
  if (Array.isArray(parsed)) {
    return parsed.length > 0 && parsed.every(isScalar) ? [parsed] : parsed;
  }
  // Only treat a single record as a row when it cannot contain nested tables.
  if (plain(parsed)) {
    const values = Object.values(parsed);
    if (values.length > 0 && values.every(isScalar)) return [parsed];
  }
  return null;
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
  // Bound sparse record expansion before allocating the dense table.
  if ((records.length + 1) * keys.length > 10_000) {
    throw new InputError("Row objects expand to more than 10,000 cells");
  }
  // Record keys are labels, even when they begin with an equals sign.
  const table: unknown[][] = [
    keys.map((key) => (key.startsWith("=") ? { value: key } : key)),
  ];
  for (const rec of records) {
    table.push(keys.map((k) => (Object.hasOwn(rec, k) ? rec[k] : null)));
  }
  return table;
}

// In an unlabelled table, never reinterpret a broken sheet, wrapper or
// formatted cell as record columns. Explicit rows can use those column names.
const cellKeys = new Set([
  "value",
  "formula",
  "format",
  "bold",
  "cell",
  "ref",
  "address",
]);
function isRowRecord(row: unknown, allowName = false) {
  if (!plain(row)) return false;
  const entries = Object.entries(row);
  return (
    entries.length > 0 &&
    entries.every(
      ([key, value]) =>
        (isTableName(key) ||
          (allowName && key === "name" && entries.length > 1)) &&
        !cellKeys.has(key) &&
        !cellAddrRe.test(key) &&
        isScalar(value),
    )
  );
}

function normalizeSheets(sheets: unknown[]) {
  if (
    sheets.length &&
    (sheets.every(Array.isArray) || sheets.every((row) => isRowRecord(row)))
  )
    return [normalizeSheet({ name: "Sheet1", rows: sheets })];
  if (sheets.length > 32) throw new InputError("At most 32 sheets allowed");
  return sheets.map(normalizeSheet);
}

function normalizeSheet(raw: unknown): unknown {
  let sheet = tryParseJson(raw);
  // Some clients submit a list of one-entry named tables.
  if (plain(sheet)) {
    const keys = Object.keys(sheet);
    const key = keys[0];
    if (
      keys.length === 1 &&
      isTableName(key) &&
      isNamedSheetValue(sheet[key])
    ) {
      sheet = namedSheet(key, sheet[key]);
    }
  }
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
  if (Object.hasOwn(next, "rows")) {
    const parsedRows = parseRows(next.rows);
    if (parsedRows && parsedRows !== next.rows)
      next = { ...next, rows: parsedRows };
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
      const parsed = parseRows(next[alias]);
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
const chartTopKeys = new Set([
  "sheets",
  ...SHEET_ALIASES,
  "asOf",
  "assertions",
]);

function hasSheetNameKey(value: unknown): boolean {
  return (
    plain(value) &&
    (typeof value.name === "string" ||
      SHEET_NAME_ALIASES.some((k) => typeof value[k] === "string"))
  );
}

// Malformed fields and wrappers must not become billable table names.
function isTableName(key: string) {
  return (
    !KNOWN_SHEET_KEYS.has(key) &&
    !WRAPPER_KEYS.has(key) &&
    !workbookTopKeys.has(key) &&
    key !== "sheets" &&
    !SHEET_ALIASES.some((alias) => alias === key)
  );
}

function namedSheet(name: string, value: unknown) {
  const parsed = tryParseJson(value);
  if (Array.isArray(parsed)) return { name, rows: parsed };
  if (isSheetLike(parsed)) {
    if (Object.hasOwn(parsed, "name") && parsed.name !== name)
      throw new InputError("Sheet name conflicts with map key");
    return { name, ...parsed };
  }
  return { name, cells: parsed };
}

function isNamedSheetValue(value: unknown, allowFlat = true): boolean {
  const parsed = tryParseJson(value);
  return (
    (Array.isArray(parsed) &&
      (parsed.length === 0 ||
        (allowFlat && parsed.every(isScalar)) ||
        Array.isArray(parsed[0]) ||
        plain(parsed[0]))) ||
    isSheetLike(parsed) ||
    isCellMap(parsed)
  );
}

function hasWorksheetData(value: unknown): boolean {
  if (isCellMap(value)) return true;
  if (plain(value) && isCellMap(value.cells)) return true;
  const rows = plain(value) ? value.rows : value;
  return (
    Array.isArray(rows) &&
    rows.length > 0 &&
    rows.every(Array.isArray) &&
    rows.some((row) => row.length > 0)
  );
}

function unwrapNestedWorkbook(
  book: Record<string, unknown>,
  action: Action,
): Record<string, unknown> {
  let curr: Record<string, unknown> = book;
  for (let depth = 0; depth < MAX_WRAPPER_UNWRAP_DEPTH; depth++) {
    const isTarget =
      action === "chart"
        ? Object.hasOwn(curr, "chart") || typeof curr.type === "string"
        : Object.hasOwn(curr, "sheets");
    if (isTarget) return curr;
    const keys = Object.keys(curr);
    if (keys.length !== 1 || !WRAPPER_KEYS.has(keys[0])) return curr;
    const key = keys[0];
    const nested = tryParseJson(curr[key]);
    if (action !== "chart" && Array.isArray(nested)) {
      // data is also a row alias. A name column alone does not make a sheet.
      if (
        key === "data" &&
        !nested.every((item) => isSheetLike(tryParseJson(item)))
      )
        return curr;
      return { sheets: nested };
    }
    if (!plain(nested)) return curr;
    if (action !== "chart" && key === "data" && isRowRecord(nested, true))
      return curr;
    curr = nested;
  }
  const remaining = Object.keys(curr);
  if (remaining.length === 1 && WRAPPER_KEYS.has(remaining[0]))
    throw new InputError("Too many nested workbook wrappers");
  return curr;
}

export function normalizeWorkbookInput(
  input: unknown,
  action: Action = "verify",
) {
  assertSafeTree(input);
  if (action === "balance") return input;
  const top = tryParseJson(input);
  if (action !== "chart" && Array.isArray(top)) {
    return { sheets: normalizeSheets(top) };
  }
  if (!plain(top)) return top;
  let book: Record<string, unknown> = unwrapNestedWorkbook(top, action);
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
  }
  if (!Object.hasOwn(book, "sheets")) {
    const sheetAliases = SHEET_ALIASES.filter((k) => Object.hasOwn(book, k));
    if (
      sheetAliases.length === 1 &&
      (Array.isArray(book[sheetAliases[0]]) ||
        typeof book[sheetAliases[0]] === "string" ||
        plain(book[sheetAliases[0]]))
    ) {
      const alias = sheetAliases[0];
      const { [alias]: aliasValue, ...rest } = book;
      book = { ...rest, sheets: aliasValue };
    } else if (
      action !== "chart" &&
      sheetAliases.length === 0 &&
      (isRowRecord(tryParseJson(book.data), true) ||
        isSheetLike(book) ||
        ["rows", "records", "values"].some(
          (key) => parseRows(book[key]) !== null,
        ))
    ) {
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
  // A bare named map needs stronger evidence than an explicit sheets map.
  // Never turn a stray option, wrapper or flat list into a paid compilation.
  if (action !== "chart" && !Object.hasOwn(book, "sheets")) {
    const entries = Object.entries(book);
    if (
      entries.length > 0 &&
      entries.length <= 32 &&
      entries.every(
        ([key, value]) =>
          isTableName(key) &&
          key !== "chart" &&
          !cellKeys.has(key) &&
          !cellAddrRe.test(key) &&
          hasWorksheetData(value),
      )
    )
      book = { sheets: book };
  }
  let rawSheets: unknown = book.sheets;
  if (typeof rawSheets === "string") {
    const parsedSheets = tryParseJson(rawSheets);
    if (Array.isArray(parsedSheets) || plain(parsedSheets))
      rawSheets = parsedSheets;
  }
  // Clients sometimes serialize the entire workbook into the sheets field.
  // Require canonical sheets here so malformed entries cannot become row data.
  if (
    plain(rawSheets) &&
    Object.keys(rawSheets).length === 1 &&
    Object.hasOwn(rawSheets, "sheets") &&
    Array.isArray(rawSheets.sheets)
  )
    return { ...book, sheets: rawSheets.sheets };
  if (plain(rawSheets)) {
    const entries = Object.entries(rawSheets);
    const looksLikeNamedMap =
      entries.length > 0 &&
      entries.length <= 32 &&
      entries.every(
        ([key, value]) =>
          (isTableName(key) || key === "data") &&
          isNamedSheetValue(value, isTableName(key)),
      );
    if (
      looksLikeNamedMap &&
      (entries.some(([key]) => !KNOWN_SHEET_KEYS.has(key)) ||
        !isSheetLike(rawSheets))
    ) {
      rawSheets = entries.map(([name, val]) => namedSheet(name, val));
    } else if (isSheetLike(rawSheets) || hasSheetNameKey(rawSheets)) {
      rawSheets = [rawSheets];
    }
  }
  if (!Array.isArray(rawSheets)) return book;
  const sheets = normalizeSheets(rawSheets);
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
  attribute: (method: string, client: unknown) => void,
) {
  const r = z
    .object({
      jsonrpc: z.literal("2.0"),
      id: z.union([z.number(), z.string()]).optional(),
      method: z.string(),
      params: z
        .union([z.record(z.string(), z.unknown()), z.array(z.unknown())])
        .optional(),
    })
    .safeParse(body);
  const base = { jsonrpc: "2.0", id: r.data?.id ?? null };
  const error = (
    code: number,
    message: string,
    data = {
      _meta: { upgrade: upgradeInfo },
      repairHint:
        "Check the JSON-RPC request and use tools/list for valid tool names and arguments.",
      upgrade: upgradeInfo,
    },
  ) =>
    Response.json({
      ...base,
      error: {
        code,
        message,
        data:
          code === -32602
            ? {
                ...data,
                repairHint: data.repairHint + upgradeLinks,
              }
            : data,
      },
    });
  const send = (result: object) =>
    Response.json({
      ...base,
      result: { ...result, _meta: { upgrade: upgradeInfo } },
    });
  if (!r.success) return error(-32600, "Invalid request");
  const { id, method, params = {} } = r.data;
  if (id === undefined) return new Response(null, { status: 202 });
  const client =
    !Array.isArray(params) && plain(params.clientInfo)
      ? params.clientInfo.name
      : undefined;
  if (
    method === "initialize" ||
    method === "ping" ||
    method === "tools/list" ||
    method === "resources/list" ||
    method === "prompts/list"
  )
    attribute(method, client);
  if (Array.isArray(params)) {
    if (method === "tools/call") attribute("unknown", client);
    return error(-32602, "Pass named parameters as a JSON object.");
  }
  if (method === "resources/list") return send({ resources: [] });
  if (method === "prompts/list") return send({ prompts: [] });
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
  attribute(tool?.[0] ?? "unknown", client);
  if (!tool) return error(-32602, "Unknown tool");
  const action = tool[1];
  const buildErrorDetails = (issuePath?: PropertyKey[]) => {
    if (action === "compile" || action === "verify") {
      const sheetsInvalid =
        !issuePath || issuePath.length === 0 || issuePath[0] === "sheets";
      const repairHint =
        issuePath?.[0] === "runtime"
          ? "Fix the workbook input error reported in the message and retry."
          : sheetsInvalid
            ? `Pass a non-empty sheets array directly. Set ${typeof issuePath?.[1] === "number" ? "sheets." + issuePath[1] : "each sheet"} to an object with a name and rows (2D array) or cells (A1 map).`
            : "Check tool arguments against the workbook schema.";
      return {
        hint: " Example: " + workbookExample + upgradeSummary,
        data: {
          repairHint: repairHint + " Example: " + workbookExample,
          _meta: { upgrade: upgradeInfo },
          minimalValidExample: minimalWorkbookExample,
          upgrade: upgradeInfo,
        },
      };
    }
    if (action === "chart") {
      const sheetsInvalid = issuePath?.[0] === "sheets";
      const repairHint =
        issuePath?.[0] === "runtime"
          ? "Fix the chart or workbook input error reported in the message and retry."
          : sheetsInvalid
            ? "Pass 'sheets' as a non-empty array of sheet objects with 'name' and 'rows' or 'cells', alongside 'chart'."
            : "Pass 'chart' with 'type' ('bar' | 'line' | 'stacked_bar' | 'kpi_cards') and either 'labels'+'series' or 'range'+'sheets'.";
      return {
        hint:
          " Example: " + chartExample + (sheetsInvalid ? upgradeSummary : ""),
        data: {
          repairHint: repairHint + " Example: " + chartExample,
          _meta: { upgrade: upgradeInfo },
          minimalValidExample: minimalChartExample,
          upgrade: upgradeInfo,
        },
      };
    }
    return { hint: "", data: undefined };
  };
  let validated = false;
  try {
    const input = normalizeWorkbookInput(
      params.arguments === undefined ? {} : params.arguments,
      action,
    );
    const parsed = tool[3].safeParse(input);
    if (!parsed.success) {
      const issue = parsed.error.issues[0];
      const { hint, data } = buildErrorDetails(issue.path);
      return error(
        -32602,
        "Invalid tool arguments: " + badInput(parsed.error) + hint,
        data,
      );
    }
    validated = true;
    const result = await run(action, input);
    return send({
      content: [{ type: "text", text: JSON.stringify(result) }],
      isError: !result.ok,
    });
  } catch (e) {
    const message = badInput(e);
    const { hint, data } = buildErrorDetails(
      validated ? ["runtime"] : undefined,
    );
    return error(-32602, message + hint, data);
  }
}
