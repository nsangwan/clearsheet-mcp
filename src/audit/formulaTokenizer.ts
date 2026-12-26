import type { FormulaEquivalence } from "./types";

export type FormulaToken =
  | { kind: "string"; raw: string }
  | { kind: "sheet_ref"; raw: string; sheet: string; ref: string; external: boolean }
  | { kind: "cell_ref"; raw: string; colAbs: boolean; col: number; rowAbs: boolean; row: number }
  | { kind: "structured_ref"; raw: string }
  | { kind: "number"; raw: string }
  | { kind: "func"; raw: string; name: string }
  | { kind: "error"; raw: string }
  | { kind: "ident"; raw: string }
  | { kind: "op"; raw: string }
  | { kind: "ws"; raw: string }
  | { kind: "other"; raw: string };

const MAX_COL = 16384;
const MAX_ROW = 1048576;

export function colIndexToLetter(n: number): string {
  let num = n;
  let out = "";
  while (num > 0) {
    const rem = (num - 1) % 26;
    out = String.fromCharCode(65 + rem) + out;
    num = Math.floor((num - 1) / 26);
  }
  return out;
}

export function letterToColIndex(letters: string): number {
  let x = 0;
  for (const ch of letters.toUpperCase()) {
    x = x * 26 + (ch.charCodeAt(0) - 64);
  }
  return x;
}

export function parseA1Cell(addr: string): {
  colAbs: boolean;
  col: number;
  rowAbs: boolean;
  row: number;
} | null {
  const m = /^(\$?)([A-Za-z]{1,3})(\$?)([1-9]\d{0,6})$/.exec(addr);
  if (!m) return null;
  const col = letterToColIndex(m[2]);
  const row = Number(m[4]);
  if (col < 1 || col > MAX_COL || row < 1 || row > MAX_ROW) return null;
  return {
    colAbs: m[1] === "$",
    col,
    rowAbs: m[3] === "$",
    row,
  };
}

export function formatA1Cell(
  col: number,
  row: number,
  colAbs = false,
  rowAbs = false,
): string | null {
  if (col < 1 || col > MAX_COL || row < 1 || row > MAX_ROW) return null;
  return `${colAbs ? "$" : ""}${colIndexToLetter(col)}${rowAbs ? "$" : ""}${row}`;
}

/**
 * Lexical tokenizer for Excel formulas. Preserves string literals, quoted sheet names
 * (including escaped '' apostrophes), external workbook prefixes ([1]Sheet!A1),
 * structured references (Table1[Col]), errors (#REF!), numbers, and cell addresses.
 */
export function tokenizeFormula(formula: string): FormulaToken[] {
  const src = formula.startsWith("=") ? formula.slice(1) : formula;
  const tokens: FormulaToken[] = [];
  let i = 0;

  while (i < src.length) {
    const ch = src[i];

    // Whitespace
    if (/\s/.test(ch)) {
      const start = i;
      while (i < src.length && /\s/.test(src[i])) i++;
      tokens.push({ kind: "ws", raw: src.slice(start, i) });
      continue;
    }

    // String literal "..." with "" escape
    if (ch === '"') {
      const start = i;
      i++;
      while (i < src.length) {
        if (src[i] === '"') {
          if (src[i + 1] === '"') {
            i += 2;
            continue;
          }
          i++;
          break;
        }
        i++;
      }
      tokens.push({ kind: "string", raw: src.slice(start, i) });
      continue;
    }

    // Quoted sheet name: 'FY 2025'!A1 or '[1]Sheet'!A1 or 'Owner''s'!A1
    if (ch === "'") {
      const start = i;
      i++;
      let unescaped = "";
      while (i < src.length) {
        if (src[i] === "'") {
          if (src[i + 1] === "'") {
            unescaped += "'";
            i += 2;
            continue;
          }
          i++;
          break;
        }
        unescaped += src[i];
        i++;
      }
      if (src[i] === "!") {
        i++;
        const refStart = i;
        while (i < src.length && /[$A-Za-z0-9]/.test(src[i])) i++;
        const ref = src.slice(refStart, i);
        const external = /\[[^\]]+\]/.test(unescaped);
        tokens.push({
          kind: "sheet_ref",
          raw: src.slice(start, i),
          sheet: unescaped,
          ref,
          external,
        });
        continue;
      }
      tokens.push({ kind: "other", raw: src.slice(start, i) });
      continue;
    }

    // Unquoted external workbook reference like [1]Sheet1!A1
    if (ch === "[") {
      const extMatch = /^\[[^\]]+\][^!\s()+\-*/^=,<>&:]+![$A-Za-z0-9]+/.exec(
        src.slice(i),
      );
      if (extMatch) {
        const raw = extMatch[0];
        const bang = raw.indexOf("!");
        tokens.push({
          kind: "sheet_ref",
          raw,
          sheet: raw.slice(0, bang),
          ref: raw.slice(bang + 1),
          external: true,
        });
        i += raw.length;
        continue;
      }
    }

    // Excel error literal
    if (ch === "#") {
      const errMatch =
        /^#(?:DIV\/0!|N\/A|NAME\?|NULL!|NUM!|REF!|VALUE!|SPILL!|CALC!|GETTING_DATA)/i.exec(
          src.slice(i),
        );
      if (errMatch) {
        tokens.push({ kind: "error", raw: errMatch[0] });
        i += errMatch[0].length;
        continue;
      }
    }

    // Numeric literal
    if (/[0-9]/.test(ch) || (ch === "." && /[0-9]/.test(src[i + 1] ?? ""))) {
      const numMatch = /^(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?/.exec(src.slice(i));
      if (numMatch) {
        tokens.push({ kind: "number", raw: numMatch[0] });
        i += numMatch[0].length;
        continue;
      }
    }

    // Identifier / sheet!ref / function / cell_ref / structured_ref
    if (/[A-Za-z_$]/.test(ch)) {
      const start = i;
      while (i < src.length && /[A-Za-z0-9_$.]/.test(src[i])) i++;
      const word = src.slice(start, i);

      // Structured reference: Table1[Column] or Table1[[#Headers],[Col]]
      if (src[i] === "[") {
        let depth = 0;
        while (i < src.length) {
          if (src[i] === "[") depth++;
          else if (src[i] === "]") {
            depth--;
            i++;
            if (depth === 0) break;
            continue;
          }
          i++;
        }
        tokens.push({ kind: "structured_ref", raw: src.slice(start, i) });
        continue;
      }

      // Unquoted Sheet!Ref
      if (src[i] === "!") {
        i++;
        const refStart = i;
        while (i < src.length && /[$A-Za-z0-9]/.test(src[i])) i++;
        const ref = src.slice(refStart, i);
        tokens.push({
          kind: "sheet_ref",
          raw: src.slice(start, i),
          sheet: word,
          ref,
          external: false,
        });
        continue;
      }

      // Function call: WORD(
      if (src[i] === "(") {
        const cleanName = word.replace(/^_xlfn\./i, "").toUpperCase();
        tokens.push({ kind: "func", raw: word, name: cleanName });
        continue;
      }

      // Cell reference?
      const parsedCell = parseA1Cell(word);
      if (parsedCell) {
        tokens.push({ kind: "cell_ref", raw: word, ...parsedCell });
        continue;
      }

      tokens.push({ kind: "ident", raw: word });
      continue;
    }

    // Two-character operators
    const two = src.slice(i, i + 2);
    if (two === "<=" || two === ">=" || two === "<>") {
      tokens.push({ kind: "op", raw: two });
      i += 2;
      continue;
    }

    // Single-character operators/punctuation
    if (/[+\-*/^=<>:&,()%@]/.test(ch)) {
      tokens.push({ kind: "op", raw: ch });
      i++;
      continue;
    }

    tokens.push({ kind: "other", raw: ch });
    i++;
  }

  return tokens;
}

function shiftRefText(
  refText: string,
  dCol: number,
  dRow: number,
): string | null {
  const cell = parseA1Cell(refText);
  if (cell) {
    const nextCol = cell.colAbs ? cell.col : cell.col + dCol;
    const nextRow = cell.rowAbs ? cell.row : cell.row + dRow;
    return formatA1Cell(nextCol, nextRow, cell.colAbs, cell.rowAbs);
  }
  // Full column ref like $A or B (when part of A:A)
  const colOnly = /^(\$?)([A-Za-z]{1,3})$/.exec(refText);
  if (colOnly) {
    const abs = colOnly[1] === "$";
    const c = letterToColIndex(colOnly[2]);
    const next = abs ? c : c + dCol;
    if (next < 1 || next > MAX_COL) return null;
    return `${abs ? "$" : ""}${colIndexToLetter(next)}`;
  }
  // Full row ref like $1 or 2 (when part of 1:1)
  const rowOnly = /^(\$?)([1-9]\d{0,6})$/.exec(refText);
  if (rowOnly) {
    const abs = rowOnly[1] === "$";
    const r = Number(rowOnly[2]);
    const next = abs ? r : r + dRow;
    if (next < 1 || next > MAX_ROW) return null;
    return `${abs ? "$" : ""}${next}`;
  }
  return refText;
}

/**
 * Translate a shared-formula master expression from (masterCol, masterRow) to
 * (targetCol, targetRow). Returns null if any translated reference goes out of Excel bounds.
 */
export function translateSharedFormula(
  masterFormula: string,
  masterCol: number,
  masterRow: number,
  targetCol: number,
  targetRow: number,
): string | null {
  const dCol = targetCol - masterCol;
  const dRow = targetRow - masterRow;
  if (dCol === 0 && dRow === 0) {
    return masterFormula.startsWith("=") ? masterFormula.slice(1) : masterFormula;
  }

  const tokens = tokenizeFormula(masterFormula);
  let out = "";

  for (let i = 0; i < tokens.length; i++) {
    const tok = tokens[i];
    if (tok.kind === "cell_ref") {
      const shifted = shiftRefText(tok.raw, dCol, dRow);
      if (!shifted) return "#REF!";
      out += shifted;
      continue;
    }
    if (tok.kind === "sheet_ref") {
      const bang = tok.raw.lastIndexOf("!");
      const prefix = tok.raw.slice(0, bang + 1);
      const shifted = shiftRefText(tok.ref, dCol, dRow);
      if (!shifted) return "#REF!";
      out += prefix + shifted;
      continue;
    }
    // Handle full-column or full-row range endpoints (e.g. A:A, 1:1)
    const prev = tokens[i - 1];
    const next = tokens[i + 1];
    const isRangeNeighbor =
      (prev?.kind === "op" && prev.raw === ":") ||
      (next?.kind === "op" && next.raw === ":");
    if (
      isRangeNeighbor &&
      (tok.kind === "ident" || tok.kind === "number") &&
      /^(\$?[A-Za-z]{1,3}|\$?[1-9]\d{0,6})$/.test(tok.raw)
    ) {
      const shifted = shiftRefText(tok.raw, dCol, dRow);
      if (!shifted) return "#REF!";
      out += shifted;
      continue;
    }

    out += tok.raw;
  }
  return out;
}

/**
 * Normalize a formula into an R1C1-like structural signature relative to (col, row),
 * allowing detection of consistent formula patterns across rows or columns.
 */
export function toR1C1Shape(
  formula: string,
  originCol: number,
  originRow: number,
): string {
  const tokens = tokenizeFormula(formula);
  let out = "";
  for (const tok of tokens) {
    if (tok.kind === "ws") continue;
    if (tok.kind === "cell_ref") {
      const cPart = tok.colAbs ? `C${tok.col}` : `C[${tok.col - originCol}]`;
      const rPart = tok.rowAbs ? `R${tok.row}` : `R[${tok.row - originRow}]`;
      out += `${rPart}${cPart}`;
      continue;
    }
    if (tok.kind === "sheet_ref") {
      const parsed = parseA1Cell(tok.ref);
      if (parsed) {
        const cPart = parsed.colAbs
          ? `C${parsed.col}`
          : `C[${parsed.col - originCol}]`;
        const rPart = parsed.rowAbs
          ? `R${parsed.row}`
          : `R[${parsed.row - originRow}]`;
        out += `${tok.sheet.toUpperCase()}!${rPart}${cPart}`;
      } else {
        out += tok.raw.toUpperCase();
      }
      continue;
    }
    if (tok.kind === "func") {
      out += tok.name;
      continue;
    }
    out += tok.raw.toUpperCase();
  }
  return out;
}

export const VOLATILE_FUNCTIONS = new Set([
  "TODAY",
  "NOW",
  "RAND",
  "RANDBETWEEN",
  "OFFSET",
  "INDIRECT",
  "CELL",
  "INFO",
]);

export function inspectFormulaTraits(formula: string): {
  hasExternalLink: boolean;
  hasVolatile: boolean;
  hasStructuredRef: boolean;
  hasPlugLiteral: boolean;
  functions: string[];
} {
  const tokens = tokenizeFormula(formula);
  let hasExternalLink = false;
  let hasVolatile = false;
  let hasStructuredRef = false;
  const functions: string[] = [];
  const nonWs = tokens.filter((t) => t.kind !== "ws");

  for (const tok of nonWs) {
    if (tok.kind === "sheet_ref" && tok.external) hasExternalLink = true;
    if (tok.kind === "structured_ref") hasStructuredRef = true;
    if (tok.kind === "func") {
      functions.push(tok.name);
      if (VOLATILE_FUNCTIONS.has(tok.name)) hasVolatile = true;
    }
  }

  // Detect formula plug: e.g. SUM(...) + 1500 or SUM(...) - 250 (nonzero numeric constant added/subtracted to an aggregation)
  let hasPlugLiteral = false;
  const hasAgg = functions.some((f) =>
    ["SUM", "SUMIF", "SUMIFS", "AVERAGE", "SUBTOTAL"].includes(f),
  );
  if (hasAgg) {
    for (let i = 1; i < nonWs.length - 1; i++) {
      const prev = nonWs[i - 1];
      const op = nonWs[i];
      const next = nonWs[i + 1];
      if (
        prev.kind === "op" &&
        prev.raw === ")" &&
        op.kind === "op" &&
        (op.raw === "+" || op.raw === "-") &&
        next.kind === "number" &&
        Number(next.raw) !== 0 &&
        Math.abs(Number(next.raw)) >= 1
      ) {
        hasPlugLiteral = true;
        break;
      }
    }
  }

  return {
    hasExternalLink,
    hasVolatile,
    hasStructuredRef,
    hasPlugLiteral,
    functions,
  };
}

export type RefMapper = (
  sheet: string,
  col: number,
  row: number,
) => { sheet: string; col: number; row: number } | null;

/**
 * Compare a v1 formula and v2 formula using mapped (sheet, row, col) identities.
 */
export function classifyFormulaEquivalence(
  v1Formula: string | undefined,
  v2Formula: string | undefined,
  v1Sheet: string,
  v2Sheet: string,
  mapV1RefToV2: RefMapper,
): FormulaEquivalence {
  if (!v1Formula && !v2Formula) return "exact_match";
  if (!v1Formula || !v2Formula) return "changed_expression";

  const norm1 = v1Formula.trim().replace(/^=/, "");
  const norm2 = v2Formula.trim().replace(/^=/, "");

  const t1 = tokenizeFormula(norm1).filter((t) => t.kind !== "ws");
  const t2 = tokenizeFormula(norm2).filter((t) => t.kind !== "ws");
  if (t1.length !== t2.length) return "changed_expression";

  let depsMatch = true;
  let indeterminate = false;

  for (let i = 0; i < t1.length; i++) {
    const a = t1[i];
    const b = t2[i];

    // If this cell_ref is the right-hand endpoint of Sheet!A1:B5, inherit the sheet from token i-2
    const prevOp1 = t1[i - 1];
    const prevRef1 = t1[i - 2];
    const prevOp2 = t2[i - 1];
    const prevRef2 = t2[i - 2];
    const effectiveV1Sheet =
      prevOp1?.kind === "op" &&
      prevOp1.raw === ":" &&
      prevRef1?.kind === "sheet_ref"
        ? prevRef1.sheet
        : v1Sheet;
    const effectiveV2Sheet =
      prevOp2?.kind === "op" &&
      prevOp2.raw === ":" &&
      prevRef2?.kind === "sheet_ref"
        ? prevRef2.sheet
        : v2Sheet;

    if (a.kind === "cell_ref" && b.kind === "cell_ref") {
      const mapped = mapV1RefToV2(effectiveV1Sheet, a.col, a.row);
      if (!mapped) {
        indeterminate = true;
      } else if (
        mapped.sheet.toUpperCase() !== effectiveV2Sheet.toUpperCase() ||
        mapped.col !== b.col ||
        mapped.row !== b.row
      ) {
        depsMatch = false;
      }
      continue;
    }

    if (a.kind === "sheet_ref" && b.kind === "sheet_ref") {
      const pa = parseA1Cell(a.ref);
      const pb = parseA1Cell(b.ref);
      if (!pa || !pb) {
        if (a.raw.toUpperCase() !== b.raw.toUpperCase()) indeterminate = true;
        continue;
      }
      const mapped = mapV1RefToV2(a.sheet, pa.col, pa.row);
      if (!mapped) {
        indeterminate = true;
      } else if (
        mapped.sheet.toUpperCase() !== b.sheet.toUpperCase() ||
        mapped.col !== pb.col ||
        mapped.row !== pb.row
      ) {
        depsMatch = false;
      }
      continue;
    }

    if (a.kind !== b.kind) return "changed_expression";
    if (a.kind === "func" && b.kind === "func") {
      if (a.name !== b.name) return "changed_expression";
      continue;
    }
    if (a.kind === "string" && b.kind === "string") {
      if (a.raw !== b.raw) return "changed_expression";
      continue;
    }
    if (a.raw.toUpperCase() !== b.raw.toUpperCase()) {
      return "changed_expression";
    }
  }

  if (!depsMatch) return "changed_dependency_set";
  if (indeterminate) return "indeterminate";
  return norm1 === norm2 && v1Sheet.toUpperCase() === v2Sheet.toUpperCase()
    ? "exact_match"
    : "structurally_equivalent";
}
