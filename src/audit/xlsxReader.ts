import { unzipSync } from "fflate";
import { XMLParser } from "fast-xml-parser";
import { hash } from "../engine/xlsxWriter";
import {
  AUDIT_LIMITS,
  AUDIT_PARSER_VERSION,
  type CellFormatKind,
  type MergedRange,
  type ParsedCell,
  type ParsedSheet,
  type ParsedWorkbook,
  type ScalarValue,
  type SheetVisibility,
} from "./types";
import {
  colIndexToLetter,
  parseA1Cell,
  translateSharedFormula,
} from "./formulaTokenizer";

export class AuditIntakeError extends Error {
  status: number;
  constructor(message: string, status = 422) {
    super(message);
    this.name = "AuditIntakeError";
    this.status = status;
  }
}

const xmlParser = new XMLParser({
  ignoreAttributes: false,
  attributeNamePrefix: "@_",
  textNodeName: "#text",
  parseTagValue: false,
  parseAttributeValue: false,
  trimValues: false,
  processEntities: false,
  removeNSPrefix: true,
});

/**
 * Single-pass XML text decoder for predefined XML 1.0 entities and numeric
 * character references (decimal and hex). Guarantees exactly-once decoding:
 * `&amp;#65;` stays `&#65;`, while `&#65;` and `&#x41;` become `A`.
 */
export function decodeXmlText(input: string): string {
  if (!input.includes("&")) return input;
  return input.replace(
    /&(?:(amp|lt|gt|quot|apos)|#(\d{1,7})|#x([0-9a-fA-F]{1,6}));/g,
    (match, named?: string, dec?: string, hex?: string) => {
      if (named) {
        switch (named) {
          case "amp":
            return "&";
          case "lt":
            return "<";
          case "gt":
            return ">";
          case "quot":
            return '"';
          case "apos":
            return "'";
        }
      }
      const code = dec ? Number.parseInt(dec, 10) : Number.parseInt(hex!, 16);
      // XML 1.0 valid Char production
      const valid =
        code === 0x9 ||
        code === 0xa ||
        code === 0xd ||
        (code >= 0x20 && code <= 0xd7ff) ||
        (code >= 0xe000 && code <= 0xfffd) ||
        (code >= 0x10000 && code <= 0x10ffff);
      if (!valid) return match;
      return String.fromCodePoint(code);
    },
  );
}

/**
 * Decode Excel OOXML `_xNNNN_` string escapes (e.g. `_x000A_` -> `\n`).
 */
export function decodeExcelEscapes(input: string): string {
  if (!input.includes("_x")) return input;
  return input.replace(/_x([0-9a-fA-F]{4})_/g, (match, hex: string) => {
    const code = Number.parseInt(hex, 16);
    if (code === 0x005f) return "_";
    if (code === 0x000a || code === 0x000d || code === 0x0009 || code >= 0x20) {
      return String.fromCharCode(code);
    }
    return match;
  });
}

function cleanText(raw: unknown): string {
  if (raw === null || raw === undefined) return "";
  return decodeExcelEscapes(decodeXmlText(String(raw)));
}

function asArray<T>(val: T | T[] | undefined | null): T[] {
  if (val === undefined || val === null) return [];
  return Array.isArray(val) ? val : [val];
}

function validateXmlSafety(
  xml: string,
  budget: { elements: number },
): void {
  if (/<!(?:DOCTYPE|ENTITY)\b/i.test(xml)) {
    throw new AuditIntakeError(
      "Rejected XML containing DOCTYPE or ENTITY declarations.",
      422,
    );
  }
  let depth = 0;
  let i = 0;
  while (i < xml.length) {
    const lt = xml.indexOf("<", i);
    if (lt === -1) break;
    const next = xml[lt + 1];
    if (next === "?" || next === "!") {
      const end = xml.indexOf(">", lt + 2);
      if (end === -1) break;
      i = end + 1;
      continue;
    }
    const gt = xml.indexOf(">", lt + 1);
    if (gt === -1) break;
    if (next === "/") {
      depth = Math.max(0, depth - 1);
    } else {
      budget.elements += 1;
      if (budget.elements > AUDIT_LIMITS.maxXmlElementsPerWorkbook) {
        throw new AuditIntakeError(
          `Workbook exceeds maximum XML element budget (${AUDIT_LIMITS.maxXmlElementsPerWorkbook.toLocaleString("en-US")} elements).`,
          413,
        );
      }
      const selfClosing = xml[gt - 1] === "/";
      if (!selfClosing) {
        depth += 1;
        if (depth > AUDIT_LIMITS.maxXmlDepth) {
          throw new AuditIntakeError(
            `Workbook XML exceeds maximum nesting depth (${AUDIT_LIMITS.maxXmlDepth}).`,
            422,
          );
        }
      }
    }
    i = gt + 1;
  }
}

function parseXmlBounded(
  xml: string,
  budget: { elements: number },
): Record<string, unknown> {
  validateXmlSafety(xml, budget);
  return xmlParser.parse(xml) as Record<string, unknown>;
}

function resolvePackagePath(baseDir: string, target: string): string {
  const normalizedTarget = target.replaceAll("\\", "/");
  if (normalizedTarget.startsWith("/")) {
    return normalizedTarget.replace(/^\/+/, "");
  }
  const parts = (baseDir ? baseDir.split("/") : []).concat(
    normalizedTarget.split("/"),
  );
  const out: string[] = [];
  for (const p of parts) {
    if (!p || p === ".") continue;
    if (p === "..") out.pop();
    else out.push(p);
  }
  return out.join("/");
}

function classifyNumFmt(
  numFmtId: number | undefined,
  customCode: string | undefined,
): CellFormatKind {
  if (numFmtId === undefined) return "general";
  if (numFmtId === 49) return "text";
  if (numFmtId === 9 || numFmtId === 10) return "percent";
  if (
    (numFmtId >= 14 && numFmtId <= 22) ||
    (numFmtId >= 45 && numFmtId <= 47)
  ) {
    return "date";
  }
  if (
    (numFmtId >= 5 && numFmtId <= 8) ||
    (numFmtId >= 37 && numFmtId <= 44)
  ) {
    return "currency";
  }
  if (numFmtId >= 1 && numFmtId <= 4) return "number";
  if (customCode) {
    const stripped = customCode.replace(/"[^"]*"/g, "").replace(/\[[^\]]*\]/g, "");
    if (stripped.includes("%")) return "percent";
    if (/[$€£¥]|A\$|USD|EUR|GBP/i.test(customCode)) return "currency";
    if (/[ymdhs]/i.test(stripped) && !/[#0]/.test(stripped)) return "date";
    if (/[#0]/.test(stripped)) return "number";
  }
  return "general";
}

function extractRichText(node: unknown): string {
  if (typeof node === "string") return cleanText(node);
  if (!node || typeof node !== "object") return "";
  const obj = node as Record<string, unknown>;
  if ("t" in obj) {
    const t = obj.t;
    if (typeof t === "string") return cleanText(t);
    if (t && typeof t === "object" && "#text" in (t as Record<string, unknown>)) {
      return cleanText((t as Record<string, unknown>)["#text"]);
    }
    return "";
  }
  if ("r" in obj) {
    return asArray(obj.r)
      .map((run) => {
        if (!run || typeof run !== "object") return "";
        const rObj = run as Record<string, unknown>;
        const t = rObj.t;
        if (typeof t === "string") return cleanText(t);
        if (
          t &&
          typeof t === "object" &&
          "#text" in (t as Record<string, unknown>)
        ) {
          return cleanText((t as Record<string, unknown>)["#text"]);
        }
        return "";
      })
      .join("");
  }
  if ("#text" in obj) return cleanText(obj["#text"]);
  return "";
}

function parseSharedStrings(
  xml: string,
  budget: { elements: number },
): string[] {
  const parsed = parseXmlBounded(xml, budget);
  const sst = parsed.sst as Record<string, unknown> | undefined;
  if (!sst) return [];
  return asArray(sst.si).map(extractRichText);
}

function parseStyles(
  xml: string,
  budget: { elements: number },
): {
  cellXfs: Array<{ numFmtId?: number; formatKind: CellFormatKind; bold: boolean }>;
} {
  const parsed = parseXmlBounded(xml, budget);
  const sheet = parsed.styleSheet as Record<string, unknown> | undefined;
  if (!sheet) return { cellXfs: [] };

  const customFmtMap = new Map<number, string>();
  const numFmts = (sheet.numFmts as Record<string, unknown> | undefined)
    ?.numFmt;
  for (const nf of asArray(numFmts)) {
    if (!nf || typeof nf !== "object") continue;
    const obj = nf as Record<string, unknown>;
    const id = Number(obj["@_numFmtId"]);
    const code = cleanText(obj["@_formatCode"]);
    if (Number.isFinite(id)) customFmtMap.set(id, code);
  }

  const boldFonts = new Set<number>();
  const fonts = (sheet.fonts as Record<string, unknown> | undefined)?.font;
  asArray(fonts).forEach((font, idx) => {
    if (font && typeof font === "object" && "b" in (font as Record<string, unknown>)) {
      const bVal = (font as Record<string, unknown>).b;
      if (bVal !== false && (typeof bVal !== "object" || (bVal as Record<string, unknown>)?.["@_val"] !== "0")) {
        boldFonts.add(idx);
      }
    }
  });

  const cellXfsRaw = (sheet.cellXfs as Record<string, unknown> | undefined)?.xf;
  const cellXfs = asArray(cellXfsRaw).map((xf) => {
    if (!xf || typeof xf !== "object") {
      return { formatKind: "general" as CellFormatKind, bold: false };
    }
    const obj = xf as Record<string, unknown>;
    const numFmtId =
      obj["@_numFmtId"] !== undefined ? Number(obj["@_numFmtId"]) : undefined;
    const fontId =
      obj["@_fontId"] !== undefined ? Number(obj["@_fontId"]) : undefined;
    return {
      numFmtId: Number.isFinite(numFmtId) ? numFmtId : undefined,
      formatKind: classifyNumFmt(
        numFmtId,
        numFmtId !== undefined ? customFmtMap.get(numFmtId) : undefined,
      ),
      bold: fontId !== undefined && boldFonts.has(fontId),
    };
  });

  return { cellXfs };
}

function parseRelationships(
  xml: string,
  budget: { elements: number },
): Map<string, { type: string; target: string; targetMode?: string }> {
  const map = new Map<
    string,
    { type: string; target: string; targetMode?: string }
  >();
  const parsed = parseXmlBounded(xml, budget);
  const rels = parsed.Relationships as Record<string, unknown> | undefined;
  if (!rels) return map;
  for (const rel of asArray(rels.Relationship)) {
    if (!rel || typeof rel !== "object") continue;
    const obj = rel as Record<string, unknown>;
    const id = cleanText(obj["@_Id"]);
    const type = cleanText(obj["@_Type"]);
    const target = cleanText(obj["@_Target"]);
    const targetMode = obj["@_TargetMode"]
      ? cleanText(obj["@_TargetMode"])
      : undefined;
    if (id && target) map.set(id, { type, target, targetMode });
  }
  return map;
}

const decoder = new TextDecoder("utf-8", { fatal: false, ignoreBOM: false });

export async function parseXlsxBytes(
  bytes: Uint8Array,
  fileName: string,
  aggregateBudget?: { decompressedBytes: number },
): Promise<ParsedWorkbook> {
  if (bytes.byteLength === 0) {
    throw new AuditIntakeError("Uploaded file is empty.", 422);
  }
  if (bytes.byteLength > AUDIT_LIMITS.maxFileBytes) {
    throw new AuditIntakeError(
      `File "${fileName}" exceeds the ${Math.round(AUDIT_LIMITS.maxFileBytes / 1024 / 1024)} MB per-file limit.`,
      413,
    );
  }

  // Check OLE2 Compound Document signature (encrypted .xlsx or legacy binary .xls)
  if (
    bytes.byteLength >= 8 &&
    bytes[0] === 0xd0 &&
    bytes[1] === 0xcf &&
    bytes[2] === 0x11 &&
    bytes[3] === 0xe0
  ) {
    throw new AuditIntakeError(
      `File "${fileName}" appears to be password-protected or legacy binary .xls format. Please save as an unencrypted .xlsx workbook and retry.`,
      415,
    );
  }

  // Verify ZIP local file header signature
  if (bytes.byteLength < 4 || bytes[0] !== 0x50 || bytes[1] !== 0x4b) {
    throw new AuditIntakeError(
      `File "${fileName}" is not a valid .xlsx (ZIP/OOXML) archive.`,
      422,
    );
  }

  const decompBudget = aggregateBudget ?? { decompressedBytes: 0 };
  let entryCount = 0;

  let entries: Record<string, Uint8Array>;
  try {
    entries = unzipSync(bytes, {
      filter(file) {
        entryCount += 1;
        if (entryCount > AUDIT_LIMITS.maxZipEntries) {
          throw new AuditIntakeError(
            `Workbook exceeds maximum archive entry limit (${AUDIT_LIMITS.maxZipEntries}).`,
            413,
          );
        }
        const lower = file.name.toLowerCase();
        // Reject macro-enabled VBA project parts immediately
        if (lower.endsWith("vbaproject.bin") || lower.includes("encryptedpackage")) {
          throw new AuditIntakeError(
            `Macro-enabled (.xlsm) or encrypted workbooks are not supported for security reasons. Save as standard .xlsx and retry.`,
            415,
          );
        }
        // Only inflate XML & rels parts needed for audit (skip embedded media/drawings/theme bloat)
        const needed =
          lower === "[content_types].xml" ||
          lower === "_rels/.rels" ||
          lower.endsWith(".rels") ||
          lower.endsWith(".xml");
        if (!needed) return false;
        decompBudget.decompressedBytes += file.originalSize || 0;
        if (decompBudget.decompressedBytes > AUDIT_LIMITS.maxDecompressedXmlBytes) {
          throw new AuditIntakeError(
            `Decompressed workbook XML exceeds the ${Math.round(AUDIT_LIMITS.maxDecompressedXmlBytes / 1024 / 1024)} MB safety limit.`,
            413,
          );
        }
        return true;
      },
    });
  } catch (err) {
    if (err instanceof AuditIntakeError) throw err;
    throw new AuditIntakeError(
      `Failed to unpack .xlsx archive "${fileName}": corrupted or unsupported ZIP structure.`,
      422,
    );
  }

  // Re-verify actual decompressed byte lengths (ZIP headers can lie about originalSize)
  let actualDecompressed = 0;
  const entryMap = new Map<string, Uint8Array>();
  for (const [name, data] of Object.entries(entries)) {
    actualDecompressed += data.byteLength;
    if (actualDecompressed > AUDIT_LIMITS.maxDecompressedXmlBytes) {
      throw new AuditIntakeError(
        `Decompressed workbook XML exceeds the ${Math.round(AUDIT_LIMITS.maxDecompressedXmlBytes / 1024 / 1024)} MB safety limit.`,
        413,
      );
    }
    const norm = name.replaceAll("\\", "/").replace(/^\/+/, "");
    const lower = norm.toLowerCase();
    if (entryMap.has(lower)) {
      throw new AuditIntakeError(
        `Workbook contains duplicate archive entry "${norm}".`,
        422,
      );
    }
    entryMap.set(lower, data);
  }

  const readEntryText = (path: string): string | null => {
    const data = entryMap.get(path.toLowerCase());
    if (!data) return null;
    return decoder.decode(data);
  };

  const xmlBudget = { elements: 0 };

  // Discover workbook path strictly via _rels/.rels officeDocument relationship
  const rootRelsXml = readEntryText("_rels/.rels");
  if (!rootRelsXml) {
    throw new AuditIntakeError(
      `Missing root relationships (_rels/.rels) in "${fileName}".`,
      422,
    );
  }
  const rootRels = parseRelationships(rootRelsXml, xmlBudget);
  let workbookPath: string | null = null;
  for (const rel of rootRels.values()) {
    if (rel.type.toLowerCase().endsWith("/officedocument")) {
      workbookPath = resolvePackagePath("", rel.target);
      break;
    }
  }
  if (!workbookPath) {
    throw new AuditIntakeError(
      `Missing officeDocument relationship in _rels/.rels for "${fileName}".`,
      422,
    );
  }

  const workbookXml = readEntryText(workbookPath);
  if (!workbookXml) {
    throw new AuditIntakeError(
      `Missing workbook XML (${workbookPath}) in "${fileName}".`,
      422,
    );
  }

  const wbDoc = parseXmlBounded(workbookXml, xmlBudget);
  const wbNode = wbDoc.workbook as Record<string, unknown> | undefined;
  if (!wbNode) {
    throw new AuditIntakeError(`Invalid workbook.xml root in "${fileName}".`, 422);
  }

  const wbPr = wbNode.workbookPr as Record<string, unknown> | undefined;
  const date1904 =
    wbPr?.["@_date1904"] === "1" || wbPr?.["@_date1904"] === "true";

  const calcPr = wbNode.calcPr as Record<string, unknown> | undefined;
  const calcModeRaw = calcPr?.["@_calcMode"];
  const calcMode =
    calcModeRaw === "manual" ||
    calcModeRaw === "auto" ||
    calcModeRaw === "autoNoTable"
      ? calcModeRaw
      : "unknown";
  const iterate =
    calcPr?.["@_iterate"] === "1" || calcPr?.["@_iterate"] === "true";

  // Resolve workbook relationships
  const wbDir = workbookPath.includes("/")
    ? workbookPath.slice(0, workbookPath.lastIndexOf("/"))
    : "";
  const wbFile = workbookPath.includes("/")
    ? workbookPath.slice(workbookPath.lastIndexOf("/") + 1)
    : workbookPath;
  const wbRelsPath = (wbDir ? wbDir + "/" : "") + "_rels/" + wbFile + ".rels";
  const wbRelsXml = readEntryText(wbRelsPath);
  const wbRels = wbRelsXml
    ? parseRelationships(wbRelsXml, xmlBudget)
    : new Map<string, { type: string; target: string; targetMode?: string }>();

  // Locate sharedStrings, styles, and externalLinks via rels
  let sharedStringsPath: string | null = null;
  let stylesPath: string | null = null;
  const externalLinks: string[] = [];

  for (const rel of wbRels.values()) {
    const t = rel.type.toLowerCase();
    if (t.endsWith("/sharedstrings")) {
      sharedStringsPath = resolvePackagePath(wbDir, rel.target);
    } else if (t.endsWith("/styles")) {
      stylesPath = resolvePackagePath(wbDir, rel.target);
    } else if (t.endsWith("/externallink")) {
      const extPath = resolvePackagePath(wbDir, rel.target);
      const extDir = extPath.includes("/")
        ? extPath.slice(0, extPath.lastIndexOf("/"))
        : "";
      const extFile = extPath.includes("/")
        ? extPath.slice(extPath.lastIndexOf("/") + 1)
        : extPath;
      const extRelsXml = readEntryText(
        (extDir ? extDir + "/" : "") + "_rels/" + extFile + ".rels",
      );
      if (extRelsXml) {
        const extRels = parseRelationships(extRelsXml, xmlBudget);
        for (const er of extRels.values()) {
          externalLinks.push(er.target);
        }
      } else {
        externalLinks.push(rel.target);
      }
    }
  }

  const sharedStrings =
    sharedStringsPath && readEntryText(sharedStringsPath)
      ? parseSharedStrings(readEntryText(sharedStringsPath)!, xmlBudget)
      : [];
  const styles =
    stylesPath && readEntryText(stylesPath)
      ? parseStyles(readEntryText(stylesPath)!, xmlBudget)
      : { cellXfs: [] };

  const rawSheets = asArray(
    (wbNode.sheets as Record<string, unknown> | undefined)?.sheet,
  );
  if (rawSheets.length === 0) {
    throw new AuditIntakeError(`Workbook "${fileName}" has no worksheets.`, 422);
  }
  if (rawSheets.length > AUDIT_LIMITS.maxSheets) {
    throw new AuditIntakeError(
      `Workbook "${fileName}" has ${rawSheets.length} sheets (maximum ${AUDIT_LIMITS.maxSheets}).`,
      413,
    );
  }

  const sheets: ParsedSheet[] = [];
  let totalCells = 0;
  let totalFormulas = 0;
  let expandedSharedFormulaChars = 0;

  for (let sheetIdx = 0; sheetIdx < rawSheets.length; sheetIdx++) {
    const sNode = rawSheets[sheetIdx] as Record<string, unknown>;
    const name = cleanText(sNode["@_name"] ?? `Sheet${sheetIdx + 1}`);
    const stateRaw = sNode["@_state"];
    const visibility: SheetVisibility =
      stateRaw === "veryHidden"
        ? "veryHidden"
        : stateRaw === "hidden"
          ? "hidden"
          : "visible";
    const rId = cleanText(sNode["@_id"] ?? sNode["@_r:id"] ?? "");
    const rel = wbRels.get(rId);
    if (!rel) {
      throw new AuditIntakeError(
        `Missing workbook relationship "${rId}" for sheet "${name}" in "${fileName}".`,
        422,
      );
    }
    // Skip chartsheets cleanly
    if (rel.type.toLowerCase().includes("chartsheet")) {
      continue;
    }
    const targetPath = resolvePackagePath(wbDir, rel.target);
    const sheetXml = readEntryText(targetPath);
    if (!sheetXml) {
      throw new AuditIntakeError(
        `Missing worksheet XML (${targetPath}) for sheet "${name}" in "${fileName}".`,
        422,
      );
    }

    const wsDoc = parseXmlBounded(sheetXml, xmlBudget);
    const ws = wsDoc.worksheet as Record<string, unknown> | undefined;
    if (!ws) {
      throw new AuditIntakeError(
        `Invalid worksheet XML root for sheet "${name}" in "${fileName}".`,
        422,
      );
    }

    // Hidden columns
    const hiddenCols: number[] = [];
    const colsNode = (ws.cols as Record<string, unknown> | undefined)?.col;
    for (const c of asArray(colsNode)) {
      if (!c || typeof c !== "object") continue;
      const co = c as Record<string, unknown>;
      if (co["@_hidden"] === "1" || co["@_hidden"] === "true") {
        const min = Number(co["@_min"] ?? 0);
        const max = Math.min(Number(co["@_max"] ?? min), min + 200);
        for (let col = min; col <= max; col++) {
          if (col > 0) hiddenCols.push(col);
        }
      }
    }

    // Merged cells
    const mergedRanges: MergedRange[] = [];
    const mergeNodes = (ws.mergeCells as Record<string, unknown> | undefined)
      ?.mergeCell;
    for (const m of asArray(mergeNodes)) {
      if (!m || typeof m !== "object") continue;
      const ref = cleanText((m as Record<string, unknown>)["@_ref"]);
      const parts = ref.split(":");
      if (parts.length === 2) {
        const a = parseA1Cell(parts[0]);
        const b = parseA1Cell(parts[1]);
        if (a && b) {
          mergedRanges.push({
            ref,
            startCol: Math.min(a.col, b.col),
            startRow: Math.min(a.row, b.row),
            endCol: Math.max(a.col, b.col),
            endRow: Math.max(a.row, b.row),
          });
        }
      }
    }

    const cells: Record<string, ParsedCell> = {};
    const hiddenRows: number[] = [];
    let maxRow = 0;
    let maxCol = 0;

    // Two-pass shared formula resolution scoped to this worksheet + array ownership ranges
    const sharedMasters = new Map<
      string,
      { formula: string; col: number; row: number; refRange?: MergedRange }
    >();
    const arrayRanges: MergedRange[] = [];
    const pendingSharedFollowers: Array<{
      addr: string;
      si: string;
      col: number;
      row: number;
    }> = [];

    const sheetData = ws.sheetData as Record<string, unknown> | undefined;
    const rows = asArray(sheetData?.row);
    let lastRowNum = 0;

    for (const rNode of rows) {
      if (!rNode || typeof rNode !== "object") continue;
      const rObj = rNode as Record<string, unknown>;
      const rowNum =
        rObj["@_r"] !== undefined ? Number(rObj["@_r"]) : lastRowNum + 1;
      lastRowNum = rowNum;
      if (rObj["@_hidden"] === "1" || rObj["@_hidden"] === "true") {
        hiddenRows.push(rowNum);
      }

      let lastColNum = 0;
      for (const cNode of asArray(rObj.c)) {
        if (!cNode || typeof cNode !== "object") continue;
        const cObj = cNode as Record<string, unknown>;

        let colNum: number;
        let actualRowNum = rowNum;
        let addr: string;

        if (cObj["@_r"]) {
          addr = String(cObj["@_r"]).toUpperCase();
          const parsedPos = parseA1Cell(addr);
          if (!parsedPos) continue;
          colNum = parsedPos.col;
          actualRowNum = parsedPos.row;
        } else {
          colNum = lastColNum + 1;
          addr = `${colIndexToLetter(colNum)}${actualRowNum}`;
        }
        lastColNum = colNum;

        const hasF = "f" in cObj && cObj.f !== undefined;
        const hasV = "v" in cObj && cObj.v !== undefined;
        const hasIs = "is" in cObj && cObj.is !== undefined;

        // Skip completely empty styled cells
        if (!hasF && !hasV && !hasIs) continue;

        totalCells += 1;
        if (totalCells > AUDIT_LIMITS.maxCellsPerWorkbook) {
          throw new AuditIntakeError(
            `Workbook "${fileName}" exceeds the ${AUDIT_LIMITS.maxCellsPerWorkbook.toLocaleString("en-US")} cell audit limit.`,
            413,
          );
        }

        maxRow = Math.max(maxRow, actualRowNum);
        maxCol = Math.max(maxCol, colNum);

        const styleIdx =
          cObj["@_s"] !== undefined ? Number(cObj["@_s"]) : undefined;
        const styleInfo =
          styleIdx !== undefined && styles.cellXfs[styleIdx]
            ? styles.cellXfs[styleIdx]
            : { formatKind: "general" as CellFormatKind, bold: false };

        const cellTypeAttr = cObj["@_t"] ? String(cObj["@_t"]) : "n";

        // Formula extraction
        let formula: string | undefined;
        let isArrayFormula = false;
        let isSharedFormula = false;

        if (hasF) {
          const fNode = cObj.f;
          if (typeof fNode === "string") {
            formula = cleanText(fNode).trim();
          } else if (fNode && typeof fNode === "object") {
            const fObj = fNode as Record<string, unknown>;
            const fType = fObj["@_t"] ? String(fObj["@_t"]) : "";
            const fText =
              "#text" in fObj ? cleanText(fObj["#text"]).trim() : "";
            if (fType === "array") {
              isArrayFormula = true;
              formula = fText || undefined;
              const refStr = fObj["@_ref"] ? String(fObj["@_ref"]) : "";
              const refParts = refStr.split(":");
              if (refParts.length === 2) {
                const a = parseA1Cell(refParts[0]);
                const b = parseA1Cell(refParts[1]);
                if (a && b) {
                  arrayRanges.push({
                    ref: refStr,
                    startCol: Math.min(a.col, b.col),
                    startRow: Math.min(a.row, b.row),
                    endCol: Math.max(a.col, b.col),
                    endRow: Math.max(a.row, b.row),
                  });
                }
              }
            } else if (fType === "shared") {
              isSharedFormula = true;
              const si =
                fObj["@_si"] !== undefined ? String(fObj["@_si"]).trim() : "";
              if (!si) {
                throw new AuditIntakeError(
                  `Shared formula at ${name}!${addr} is missing required si attribute.`,
                  422,
                );
              }
              if (fText) {
                formula = fText;
                if (sharedMasters.has(si)) {
                  throw new AuditIntakeError(
                    `Duplicate shared formula master si="${si}" in sheet "${name}".`,
                    422,
                  );
                }
                let refRange: MergedRange | undefined;
                const refStr = fObj["@_ref"] ? String(fObj["@_ref"]) : "";
                if (refStr) {
                  const rp = refStr.split(":");
                  const a = parseA1Cell(rp[0]);
                  const b = rp[1] ? parseA1Cell(rp[1]) : a;
                  if (a && b) {
                    refRange = {
                      ref: refStr,
                      startCol: Math.min(a.col, b.col),
                      startRow: Math.min(a.row, b.row),
                      endCol: Math.max(a.col, b.col),
                      endRow: Math.max(a.row, b.row),
                    };
                  }
                }
                sharedMasters.set(si, {
                  formula: fText,
                  col: colNum,
                  row: actualRowNum,
                  refRange,
                });
              } else {
                pendingSharedFollowers.push({
                  addr,
                  si,
                  col: colNum,
                  row: actualRowNum,
                });
              }
            } else {
              formula = fText || undefined;
            }
          }
          if (formula && formula.length > AUDIT_LIMITS.maxFormulaLength) {
            throw new AuditIntakeError(
              `Formula at ${name}!${addr} exceeds ${AUDIT_LIMITS.maxFormulaLength} characters.`,
              422,
            );
          }
          totalFormulas += 1;
        }

        // Value extraction
        let type: ParsedCell["type"] = "blank";
        let value: ScalarValue = null;
        let errorCode: string | undefined;
        let hasCachedValue = false;

        if (cellTypeAttr === "inlineStr" && hasIs) {
          type = "string";
          value = extractRichText(cObj.is);
          hasCachedValue = true;
        } else if (hasV) {
          const rawV =
            typeof cObj.v === "object" && cObj.v !== null
              ? "#text" in (cObj.v as Record<string, unknown>)
                ? String((cObj.v as Record<string, unknown>)["#text"])
                : ""
              : String(cObj.v);

          if (cellTypeAttr === "s") {
            const idx = Number(rawV);
            type = "string";
            value =
              Number.isInteger(idx) && idx >= 0 && idx < sharedStrings.length
                ? sharedStrings[idx]
                : "";
            hasCachedValue = true;
          } else if (cellTypeAttr === "str") {
            type = "string";
            value = cleanText(rawV);
            hasCachedValue = true;
          } else if (cellTypeAttr === "b") {
            type = "boolean";
            value = rawV === "1" || rawV.toLowerCase() === "true";
            hasCachedValue = true;
          } else if (cellTypeAttr === "e") {
            type = "error";
            errorCode = cleanText(rawV).trim().toUpperCase();
            value = errorCode;
            hasCachedValue = true;
          } else {
            // Numeric (default)
            const trimmed = rawV.trim();
            if (trimmed !== "") {
              const num = Number(trimmed);
              if (Number.isFinite(num)) {
                type = "number";
                value = num;
                hasCachedValue = true;
              } else {
                type = "string";
                value = cleanText(rawV);
                hasCachedValue = true;
              }
            }
          }
        }

        if (
          typeof value === "string" &&
          value.length > AUDIT_LIMITS.maxCellTextLength
        ) {
          value = value.slice(0, AUDIT_LIMITS.maxCellTextLength);
        }

        cells[addr] = {
          addr,
          col: colNum,
          row: actualRowNum,
          type,
          value,
          formula,
          isArrayFormula: isArrayFormula || undefined,
          isSharedFormula: isSharedFormula || undefined,
          hasCachedValue,
          cachedValue: hasCachedValue ? value : null,
          errorCode,
          numFmtId: styleInfo.numFmtId,
          formatKind: styleInfo.formatKind,
          bold: styleInfo.bold || undefined,
        };
      }
    }

    // Resolve shared formula followers (including followers appearing before their master)
    for (const follower of pendingSharedFollowers) {
      const master = sharedMasters.get(follower.si);
      const cell = cells[follower.addr];
      if (!cell) continue;
      if (!master) {
        throw new AuditIntakeError(
          `Shared formula follower at ${name}!${follower.addr} references missing master si="${follower.si}".`,
          422,
        );
      }
      if (
        master.refRange &&
        (follower.col < master.refRange.startCol ||
          follower.col > master.refRange.endCol ||
          follower.row < master.refRange.startRow ||
          follower.row > master.refRange.endRow)
      ) {
        throw new AuditIntakeError(
          `Shared formula follower at ${name}!${follower.addr} lies outside master range ${master.refRange.ref}.`,
          422,
        );
      }
      const translated = translateSharedFormula(
        master.formula,
        master.col,
        master.row,
        follower.col,
        follower.row,
      );
      if (translated) {
        expandedSharedFormulaChars += translated.length;
        if (expandedSharedFormulaChars > 2_000_000) {
          throw new AuditIntakeError(
            `Expanded shared formulas in "${name}" exceed safety text budget.`,
            413,
          );
        }
        cell.formula = translated;
      }
    }

    // Mark all cells inside multi-cell array ranges as array-owned
    if (arrayRanges.length > 0) {
      for (const cell of Object.values(cells)) {
        if (cell.isArrayFormula) continue;
        for (const ar of arrayRanges) {
          if (
            cell.col >= ar.startCol &&
            cell.col <= ar.endCol &&
            cell.row >= ar.startRow &&
            cell.row <= ar.endRow
          ) {
            cell.isArrayFormula = true;
            break;
          }
        }
      }
    }

    sheets.push({
      name,
      index: sheetIdx,
      visibility,
      maxRow,
      maxCol,
      cells,
      mergedRanges,
      hiddenRows,
      hiddenCols,
    });
  }

  const sha256 = await hash(new Uint8Array(bytes));
  return {
    fileName,
    format: "xlsx",
    sha256,
    byteLength: bytes.byteLength,
    date1904,
    calcMode,
    iterate,
    externalLinks,
    sheets,
    cellCount: totalCells,
    formulaCount: totalFormulas,
    parserVersion: AUDIT_PARSER_VERSION,
  };
}

function detectDelimiter(text: string): string {
  let quoted = false;
  for (const ch of text) {
    if (ch === '"') quoted = !quoted;
    if (quoted) continue;
    if (ch === "\t") return "\t";
    if (ch === "\n" || ch === "\r") break;
  }
  return ",";
}

function parseCsvFormattedNumber(
  text: string,
): { value: number; formatKind: CellFormatKind } | null {
  const accounting = text.startsWith("(") && text.endsWith(")");
  const m = /^([+-]?)(A\$|[$€£])?\s*([\d.,]+)(%?)$/.exec(
    accounting ? text.slice(1, -1).trim() : text,
  );
  if (!m) return null;
  const [, sign, symbol, digits, pct] = m;
  if ((accounting && sign) || (symbol && pct) || /^0\d/.test(digits)) {
    return null;
  }
  let decimal: string;
  if (/^[1-9]\d{0,2}(?:,\d{3})+(?:\.\d+)?$/.test(digits)) {
    decimal = digits.replaceAll(",", "");
  } else if (/^(?:\d+|[1-9]\d{0,2}(?:\.\d{3})+),\d+$/.test(digits)) {
    decimal = digits.replaceAll(".", "").replace(",", ".");
  } else if (/^(?:\d+(?:\.\d+)?|\.\d+)$/.test(digits)) {
    decimal = digits;
  } else {
    return null;
  }
  if (/^\d{16}/.test(decimal)) return null;
  const amount = Number(decimal + (pct ? "e-2" : ""));
  if (!Number.isFinite(amount)) return null;
  return {
    value: accounting || sign === "-" ? -amount : amount,
    formatKind: pct ? "percent" : symbol ? "currency" : "number",
  };
}

/**
 * Parse CSV/TSV into ParsedWorkbook for audit/diff (preserving leading zeros,
 * long IDs, formula-looking text, EU/US decimals, accounting parentheses; no auto-totals).
 */
export async function parseDelimitedBytes(
  bytes: Uint8Array,
  fileName: string,
): Promise<ParsedWorkbook> {
  if (bytes.byteLength === 0) {
    throw new AuditIntakeError("Uploaded CSV/TSV file is empty.", 422);
  }
  if (bytes.byteLength > AUDIT_LIMITS.maxFileBytes) {
    throw new AuditIntakeError(
      `File "${fileName}" exceeds the ${Math.round(AUDIT_LIMITS.maxFileBytes / 1024 / 1024)} MB per-file limit.`,
      413,
    );
  }
  const text = decoder
    .decode(bytes)
    .replace(/^\ufeff/, "")
    .replace(/\r\n?/g, "\n")
    .replace(/(?<!\n)\n+$/, "");
  const sep = detectDelimiter(text);
  const format = sep === "\t" ? "tsv" : "csv";

  const cells: Record<string, ParsedCell> = {};
  let rowNum = 1;
  let colNum = 1;
  let maxCol = 0;
  let field = "";
  let quoted = false;
  let totalCells = 0;

  const commitField = () => {
    const trimmed = field.trim();
    if (trimmed !== "") {
      totalCells += 1;
      if (totalCells > AUDIT_LIMITS.maxCellsPerWorkbook) {
        throw new AuditIntakeError(
          `File "${fileName}" exceeds the ${AUDIT_LIMITS.maxCellsPerWorkbook.toLocaleString("en-US")} cell audit limit.`,
          413,
        );
      }
      const addr = `${colIndexToLetter(colNum)}${rowNum}`;
      let type: ParsedCell["type"] = "string";
      let value: ScalarValue = field;
      let formatKind: CellFormatKind = "general";

      if (!/^[+-]?(?:0\d+|\d{16,})$/.test(trimmed)) {
        if (
          /^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:e[+-]?\d+)?$/i.test(trimmed) &&
          Number.isFinite(Number(trimmed))
        ) {
          type = "number";
          value = Number(trimmed);
          formatKind = "number";
        } else {
          const parsedNum = parseCsvFormattedNumber(trimmed);
          if (parsedNum) {
            type = "number";
            value = parsedNum.value;
            formatKind = parsedNum.formatKind;
          }
        }
      }

      cells[addr] = {
        addr,
        col: colNum,
        row: rowNum,
        type,
        value,
        hasCachedValue: true,
        cachedValue: value,
        formatKind,
        bold: rowNum === 1 || undefined,
      };
      maxCol = Math.max(maxCol, colNum);
    }
    field = "";
  };

  for (let i = 0; i <= text.length; i++) {
    const ch = text[i];
    if (quoted) {
      if (ch === undefined) {
        throw new AuditIntakeError("CSV/TSV has an unclosed quote.", 422);
      }
      if (ch !== '"') field += ch;
      else if (text[i + 1] === '"') {
        field += '"';
        i++;
      } else {
        quoted = false;
      }
    } else if (ch === '"' && !field) {
      quoted = true;
    } else if (ch === sep || ch === "\n" || ch === undefined) {
      commitField();
      if (ch === sep) {
        colNum += 1;
      } else if (ch === "\n") {
        rowNum += 1;
        colNum = 1;
      }
    } else {
      field += ch;
    }
  }

  // Use canonical sheet name "Data" for CSV/TSV so v1.csv vs v2.csv align directly
  const sheetName = "Data";

  return {
    fileName,
    format,
    sha256: await hash(new Uint8Array(bytes)),
    byteLength: bytes.byteLength,
    date1904: false,
    calcMode: "unknown",
    iterate: false,
    externalLinks: [],
    sheets: [
      {
        name: sheetName,
        index: 0,
        visibility: "visible",
        maxRow: rowNum,
        maxCol,
        cells,
        mergedRanges: [],
        hiddenRows: [],
        hiddenCols: [],
      },
    ],
    cellCount: totalCells,
    formulaCount: 0,
    parserVersion: AUDIT_PARSER_VERSION,
  };
}

export async function parseWorkbookUpload(
  bytes: Uint8Array,
  fileName: string,
  aggregateBudget?: { decompressedBytes: number },
): Promise<ParsedWorkbook> {
  const lower = fileName.toLowerCase();
  if (lower.endsWith(".csv") || lower.endsWith(".tsv") || lower.endsWith(".txt")) {
    return parseDelimitedBytes(bytes, fileName);
  }
  return parseXlsxBytes(bytes, fileName, aggregateBudget);
}
