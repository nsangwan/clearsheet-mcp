import {
  AUDIT_LIMITS,
  DEFAULT_MATERIALITY,
  type AlignmentConfidence,
  type AuditFinding,
  type MaterialityPolicy,
  type ParsedCell,
  type ParsedSheet,
  type ParsedWorkbook,
  type SheetAlignmentInfo,
  type StructuralChange,
  type VarianceItem,
} from "./types";
import {
  classifyFormulaEquivalence,
  colIndexToLetter,
  type RefMapper,
} from "./formulaTokenizer";

export type DiffResult = {
  sheetAlignments: SheetAlignmentInfo[];
  variances: VarianceItem[];
  diffFindings: AuditFinding[];
  structuralChanges: StructuralChange[];
  variancesCapped: boolean;
  netMaterialDelta: number;
};

/**
 * Shared financial percentage-change and materiality calculation used identically across
 * server diff engine, chat tool outputs, XLSX formulas, Markdown, and HTML exports.
 */
export function computeFinancialVariance(
  baseline: number,
  revised: number,
  policy: MaterialityPolicy,
): {
  signedDelta: number;
  absDelta: number;
  pctDelta: number | null;
  pctDisplay: string;
  isMaterial: boolean;
} {
  const signedDelta = revised - baseline;
  const absDelta = Math.abs(signedDelta);

  let pctDelta: number | null;
  let pctDisplay: string;

  if (baseline === 0) {
    if (revised === 0) {
      pctDelta = 0;
      pctDisplay = "0%";
    } else {
      pctDelta = null;
      pctDisplay = "New / N/A";
    }
  } else {
    pctDelta = signedDelta / Math.abs(baseline);
    const pctNum = pctDelta * 100;
    pctDisplay = `${pctNum >= 0 ? "+" : ""}${pctNum.toFixed(2)}%`;
  }

  let isMaterial: boolean;
  if (absDelta === 0) {
    isMaterial = false;
  } else if (policy.mode === "OR") {
    isMaterial =
      absDelta >= policy.minAbsDelta ||
      (pctDelta !== null && Math.abs(pctDelta) >= policy.minPctDelta);
  } else {
    isMaterial =
      absDelta >= policy.minAbsDelta &&
      (pctDelta === null || Math.abs(pctDelta) >= policy.minPctDelta);
  }

  return { signedDelta, absDelta, pctDelta, pctDisplay, isMaterial };
}

function normalizeLabel(v: unknown): string {
  if (v === null || v === undefined) return "";
  return String(v).trim().replace(/\s+/g, " ").toLowerCase();
}

/**
 * Index all populated cells in a sheet by row number in O(N_cells) time/memory.
 */
function indexCellsByRow(sheet: ParsedSheet): Map<number, ParsedCell[]> {
  const byRow = new Map<number, ParsedCell[]>();
  for (const cell of Object.values(sheet.cells)) {
    let arr = byRow.get(cell.row);
    if (!arr) {
      arr = [];
      byRow.set(cell.row, arr);
    }
    arr.push(cell);
  }
  return byRow;
}

function isTextHeaderRow(cells: ParsedCell[] | undefined): boolean {
  if (!cells || cells.length === 0) return false;
  let hasString = false;
  for (const c of cells) {
    if (c.type === "number" || c.formula !== undefined) return false;
    if (c.type === "string" && String(c.value ?? "").trim().length > 0) {
      hasString = true;
    }
  }
  return hasString;
}

function detectKeyColumn(
  byRow: Map<number, ParsedCell[]>,
): number | null {
  const counts = new Map<number, number>();
  let checkedRows = 0;
  const sortedRows = [...byRow.keys()].sort((a, b) => a - b);
  for (const row of sortedRows) {
    if (row === 1) continue;
    checkedRows += 1;
    if (checkedRows > 250) break;
    const rowCells = byRow.get(row)!;
    for (const c of rowCells) {
      if (c.col <= 4 && c.type === "string" && String(c.value ?? "").trim().length > 0) {
        counts.set(c.col, (counts.get(c.col) ?? 0) + 1);
      }
    }
  }
  for (let col = 1; col <= 4; col++) {
    if ((counts.get(col) ?? 0) >= 2) return col;
  }
  // Single data-row sheet with a string label in col 1..4
  for (let col = 1; col <= 4; col++) {
    if ((counts.get(col) ?? 0) >= 1) return col;
  }
  return null;
}

type RowDescriptor = {
  row: number;
  rawLabel: string;
  normLabel: string;
  compositeKey: string;
  isSectionHeader: boolean;
  hasNumericOrFormula: boolean;
};

function buildRowDescriptors(
  byRow: Map<number, ParsedCell[]>,
  keyCol: number,
): RowDescriptor[] {
  const descriptors: RowDescriptor[] = [];
  const sortedRows = [...byRow.keys()].sort((a, b) => a - b);
  let activeSection = "";

  for (const r of sortedRows) {
    const rowCells = byRow.get(r)!;
    let keyCell: ParsedCell | undefined;
    let dataCells = 0;
    for (const c of rowCells) {
      if (c.col === keyCol) keyCell = c;
      else if (c.type === "number" || c.formula !== undefined) dataCells += 1;
    }
    const rawLabel =
      keyCell && keyCell.value !== null && keyCell.value !== undefined
        ? String(keyCell.value).trim()
        : "";
    const normLabel = normalizeLabel(rawLabel);
    const hasNumericOrFormula =
      dataCells > 0 ||
      Boolean(keyCell && (keyCell.type === "number" || keyCell.formula !== undefined));

    const isSectionHeader = r > 1 && normLabel.length > 0 && dataCells === 0;
    if (isSectionHeader) {
      activeSection = normLabel;
    }

    const compositeKey =
      normLabel && activeSection && !isSectionHeader
        ? `${activeSection} :: ${normLabel}`
        : normLabel;

    descriptors.push({
      row: r,
      rawLabel,
      normLabel,
      compositeKey,
      isSectionHeader,
      hasNumericOrFormula,
    });
  }
  return descriptors;
}

type AlignedRowPair = {
  v1Row: number;
  v2Row: number;
  label: string;
  confidence: AlignmentConfidence;
};

/**
 * Binary-search nearest anchor in O(log A) time.
 */
function estimateOffsetBinary(
  anchors: AlignedRowPair[],
  v1Row: number,
): number {
  if (anchors.length === 0) return 0;
  let lo = 0;
  let hi = anchors.length - 1;
  while (lo < hi) {
    const mid = (lo + hi) >> 1;
    if (anchors[mid].v1Row < v1Row) lo = mid + 1;
    else hi = mid;
  }
  let best = anchors[lo];
  if (lo > 0) {
    const prev = anchors[lo - 1];
    if (Math.abs(prev.v1Row - v1Row) < Math.abs(best.v1Row - v1Row)) {
      best = prev;
    }
  }
  return best.v2Row - best.v1Row;
}

/**
 * Bounded O(N log N) sparse confidence-aware row alignment:
 * 1. Iterates ONLY populated rows (never maxRow * maxCol).
 * 2. Matches unique section-aware composite keys first.
 * 3. Indexes remaining v2 rows by normLabel; if a duplicate label group has >1 unmatched
 *    rows on EITHER side within the ±64-row window, marks ALL rows in that duplicate group
 *    as "ambiguous" (never letting one duplicate consume a candidate and turn another into
 *    a false "anchored" match!).
 * 4. Aligns unlabelled data rows via nearest-anchor coordinate offset so real data rows
 *    are never silently dropped.
 */
function alignSheetRows(
  v1ByRow: Map<number, ParsedCell[]>,
  v2ByRow: Map<number, ParsedCell[]>,
  explicitKeyCol?: number,
): {
  pairs: AlignedRowPair[];
  keyColumn: number | null;
  rowsInserted: number;
  rowsDeleted: number;
  ambiguousRows: number;
  overallConfidence: AlignmentConfidence;
  v1ToV2Row: Map<number, number>;
  row1IsHeader: boolean;
} {
  const keyCol =
    explicitKeyCol ?? detectKeyColumn(v2ByRow) ?? detectKeyColumn(v1ByRow);
  const row1IsHeader =
    isTextHeaderRow(v1ByRow.get(1)) && isTextHeaderRow(v2ByRow.get(1));

  if (!keyCol) {
    const pairs: AlignedRowPair[] = [];
    const v1ToV2Row = new Map<number, number>();
    const allRows = new Set([...v1ByRow.keys(), ...v2ByRow.keys()]);
    const sorted = [...allRows].sort((a, b) => a - b);
    let rowsInserted = 0;
    let rowsDeleted = 0;
    for (const r of sorted) {
      const has1 = v1ByRow.has(r);
      const has2 = v2ByRow.has(r);
      if (has1 && has2) {
        pairs.push({
          v1Row: r,
          v2Row: r,
          label: `Row ${r}`,
          confidence: "coordinate_fallback",
        });
        v1ToV2Row.set(r, r);
      } else if (has2) {
        rowsInserted += 1;
      } else {
        rowsDeleted += 1;
      }
    }
    return {
      pairs,
      keyColumn: null,
      rowsInserted,
      rowsDeleted,
      ambiguousRows: 0,
      overallConfidence: "coordinate_fallback",
      v1ToV2Row,
      row1IsHeader,
    };
  }

  const d1 = buildRowDescriptors(v1ByRow, keyCol);
  const d2 = buildRowDescriptors(v2ByRow, keyCol);

  const countByComposite1 = new Map<string, number>();
  const countByComposite2 = new Map<string, number>();
  for (const d of d1) {
    if (d.compositeKey) {
      countByComposite1.set(
        d.compositeKey,
        (countByComposite1.get(d.compositeKey) ?? 0) + 1,
      );
    }
  }
  for (const d of d2) {
    if (d.compositeKey) {
      countByComposite2.set(
        d.compositeKey,
        (countByComposite2.get(d.compositeKey) ?? 0) + 1,
      );
    }
  }

  const v2ByUniqueComposite = new Map<string, RowDescriptor>();
  for (const d of d2) {
    if (d.compositeKey && countByComposite2.get(d.compositeKey) === 1) {
      v2ByUniqueComposite.set(d.compositeKey, d);
    }
  }

  const matchedV1 = new Set<number>();
  const matchedV2 = new Set<number>();
  const pairs: AlignedRowPair[] = [];
  const v1ToV2Row = new Map<number, number>();

  // Match row 1 directly if both sheets have a text header on row 1
  if (row1IsHeader && v1ByRow.has(1) && v2ByRow.has(1)) {
    const h1 = d1.find((d) => d.row === 1);
    const h2 = d2.find((d) => d.row === 1);
    pairs.push({
      v1Row: 1,
      v2Row: 1,
      label: h2?.rawLabel || h1?.rawLabel || "Header",
      confidence: explicitKeyCol ? "explicit" : "unique_key",
    });
    matchedV1.add(1);
    matchedV2.add(1);
    v1ToV2Row.set(1, 1);
  }

  // Pass 1: Unique section-aware composite keys
  for (const r1 of d1) {
    if (matchedV1.has(r1.row) || !r1.compositeKey) continue;
    if (countByComposite1.get(r1.compositeKey) !== 1) continue;
    const r2 = v2ByUniqueComposite.get(r1.compositeKey);
    if (r2 && !matchedV2.has(r2.row)) {
      pairs.push({
        v1Row: r1.row,
        v2Row: r2.row,
        label: r2.rawLabel || r1.rawLabel || `Row ${r2.row}`,
        confidence: explicitKeyCol ? "explicit" : "unique_key",
      });
      matchedV1.add(r1.row);
      matchedV2.add(r2.row);
      v1ToV2Row.set(r1.row, r2.row);
    }
  }

  // Pass 2: Indexed duplicate-group-aware matching within ±64 rows of nearest anchor
  const anchors = [...pairs].sort((a, b) => a.v1Row - b.v1Row);
  const unmatchedV1ByLabel = new Map<string, RowDescriptor[]>();
  const unmatchedV2ByLabel = new Map<string, RowDescriptor[]>();

  for (const r1 of d1) {
    if (matchedV1.has(r1.row) || !r1.normLabel) continue;
    let list = unmatchedV1ByLabel.get(r1.normLabel);
    if (!list) {
      list = [];
      unmatchedV1ByLabel.set(r1.normLabel, list);
    }
    list.push(r1);
  }
  for (const r2 of d2) {
    if (matchedV2.has(r2.row) || !r2.normLabel) continue;
    let list = unmatchedV2ByLabel.get(r2.normLabel);
    if (!list) {
      list = [];
      unmatchedV2ByLabel.set(r2.normLabel, list);
    }
    list.push(r2);
  }

  let ambiguousRows = 0;

  for (const [label, v1Group] of unmatchedV1ByLabel) {
    const v2Group = unmatchedV2ByLabel.get(label);
    if (!v2Group || v2Group.length === 0) continue;

    // If ONLY 1 unmatched row on each side and within ±64 rows of anchor offset -> anchored
    if (v1Group.length === 1 && v2Group.length === 1) {
      const r1 = v1Group[0];
      const r2 = v2Group[0];
      const expectedV2 = r1.row + estimateOffsetBinary(anchors, r1.row);
      if (Math.abs(r2.row - expectedV2) <= 64) {
        pairs.push({
          v1Row: r1.row,
          v2Row: r2.row,
          label: r2.rawLabel || r1.rawLabel,
          confidence: "anchored",
        });
        matchedV1.add(r1.row);
        matchedV2.add(r2.row);
        v1ToV2Row.set(r1.row, r2.row);
      }
      continue;
    }

    // Multiple duplicate rows on v1 or v2 -> mark EVERY paired row in this group as AMBIGUOUS
    // Binary-search sorted v2Group to scan ONLY within [expectedV2 - 64, expectedV2 + 64] (strict O(N log N))
    const usedV2 = new Set<number>();
    const lowerBoundV2 = (targetRow: number) => {
      let lo = 0;
      let hi = v2Group.length;
      while (lo < hi) {
        const mid = (lo + hi) >> 1;
        if (v2Group[mid].row < targetRow) lo = mid + 1;
        else hi = mid;
      }
      return lo;
    };
    for (const r1 of v1Group) {
      const expectedV2 = r1.row + estimateOffsetBinary(anchors, r1.row);
      let best: RowDescriptor | null = null;
      let bestDist = Infinity;
      const startIdx = lowerBoundV2(expectedV2 - 64);
      for (let idx = startIdx; idx < v2Group.length; idx++) {
        const r2 = v2Group[idx];
        if (r2.row > expectedV2 + 64) break;
        if (usedV2.has(r2.row)) continue;
        const dist = Math.abs(r2.row - expectedV2);
        if (dist < bestDist) {
          bestDist = dist;
          best = r2;
        }
      }
      if (best) {
        usedV2.add(best.row);
        pairs.push({
          v1Row: r1.row,
          v2Row: best.row,
          label: best.rawLabel || r1.rawLabel,
          confidence: "ambiguous",
        });
        matchedV1.add(r1.row);
        matchedV2.add(best.row);
        ambiguousRows += 1;
      }
    }
  }

  // Pass 3: Unlabelled data rows (e.g. total row without label in keyCol) aligned by anchor offset
  const d2ByRowNum = new Map<number, RowDescriptor>();
  for (const r2 of d2) d2ByRowNum.set(r2.row, r2);
  for (const r1 of d1) {
    if (matchedV1.has(r1.row) || r1.normLabel || !r1.hasNumericOrFormula) continue;
    const expectedV2 = r1.row + estimateOffsetBinary(anchors, r1.row);
    const r2 = d2ByRowNum.get(expectedV2);
    if (r2 && !matchedV2.has(r2.row) && !r2.normLabel && r2.hasNumericOrFormula) {
      pairs.push({
        v1Row: r1.row,
        v2Row: r2.row,
        label: `Row ${r2.row}`,
        confidence: "coordinate_fallback",
      });
      matchedV1.add(r1.row);
      matchedV2.add(r2.row);
      v1ToV2Row.set(r1.row, r2.row);
    }
  }

  pairs.sort((a, b) => a.v2Row - b.v2Row);
  const rowsInserted = d2.filter(
    (d) => !matchedV2.has(d.row) && (d.normLabel || d.hasNumericOrFormula),
  ).length;
  const rowsDeleted = d1.filter(
    (d) => !matchedV1.has(d.row) && (d.normLabel || d.hasNumericOrFormula),
  ).length;

  const overallConfidence: AlignmentConfidence =
    ambiguousRows > 0
      ? "ambiguous"
      : explicitKeyCol
        ? "explicit"
        : pairs.some((p) => p.confidence === "anchored")
          ? "anchored"
          : "unique_key";

  return {
    pairs,
    keyColumn: keyCol,
    rowsInserted,
    rowsDeleted,
    ambiguousRows,
    overallConfidence,
    v1ToV2Row,
    row1IsHeader,
  };
}

export function diffWorkbooks(
  v1: ParsedWorkbook,
  v2: ParsedWorkbook,
  options?: {
    sheetMappings?: Record<string, string>;
    keyColumns?: Record<string, number>;
    materiality?: MaterialityPolicy;
  },
): DiffResult {
  const sheetMappings = options?.sheetMappings ?? {};
  const keyColumns = options?.keyColumns ?? {};
  const policy = options?.materiality ?? DEFAULT_MATERIALITY;

  const sheetAlignments: SheetAlignmentInfo[] = [];
  const variances: VarianceItem[] = [];
  const diffFindings: AuditFinding[] = [];
  const structuralChanges: StructuralChange[] = [];
  let variancesCapped = false;

  if (v1.date1904 !== v2.date1904) {
    const msg = `Baseline uses ${v1.date1904 ? "1904" : "1900"} date system while Revised uses ${v2.date1904 ? "1904" : "1900"} date system (1,462-day offset).`;
    diffFindings.push({
      id: "f_date_epoch_mismatch",
      severity: "high",
      category: "date_epoch_mismatch",
      sheet: "Workbook",
      title: "Date epoch mismatch (1900 vs 1904)",
      detail: msg,
      disposition: "open",
    });
    structuralChanges.push({
      id: "sc_date_epoch_mismatch",
      kind: "date_epoch_mismatch",
      sheet: "Workbook",
      detail: msg,
      severity: "high",
    });
  }

  const v2ByUpper = new Map<string, ParsedSheet>();
  for (const s of v2.sheets) v2ByUpper.set(s.name.toUpperCase(), s);

  const matchedV2Names = new Set<string>();
  const pairedSheets: Array<{
    v1Sheet: ParsedSheet;
    v2Sheet: ParsedSheet;
    mapped: boolean;
  }> = [];

  for (const s1 of v1.sheets) {
    const mappedTarget = sheetMappings[s1.name];
    if (mappedTarget && v2ByUpper.has(mappedTarget.toUpperCase())) {
      const s2 = v2ByUpper.get(mappedTarget.toUpperCase())!;
      if (!matchedV2Names.has(s2.name)) {
        matchedV2Names.add(s2.name);
        pairedSheets.push({ v1Sheet: s1, v2Sheet: s2, mapped: true });
        structuralChanges.push({
          id: `sc_map_${s1.name}_${s2.name}`,
          kind: "sheet_mapped",
          sheet: s2.name,
          detail: `Mapped baseline sheet "${s1.name}" -> revised sheet "${s2.name}"`,
          severity: "info",
        });
        continue;
      }
    }

    const exact = v2ByUpper.get(s1.name.toUpperCase());
    if (exact && !matchedV2Names.has(exact.name)) {
      matchedV2Names.add(exact.name);
      pairedSheets.push({ v1Sheet: s1, v2Sheet: exact, mapped: false });
    } else {
      sheetAlignments.push({
        v1Sheet: s1.name,
        v2Sheet: null,
        status: "removed",
        keyColumn: null,
        rowsMatched: 0,
        rowsInserted: 0,
        rowsDeleted: s1.maxRow,
        ambiguousRows: 0,
        confidence: "explicit",
      });
      structuralChanges.push({
        id: `sc_removed_${s1.name}`,
        kind: "sheet_removed",
        sheet: s1.name,
        detail: `Worksheet "${s1.name}" present in baseline but missing in revised workbook`,
        severity: "high",
      });
    }
  }

  for (const s2 of v2.sheets) {
    if (!matchedV2Names.has(s2.name)) {
      sheetAlignments.push({
        v1Sheet: null,
        v2Sheet: s2.name,
        status: "added",
        keyColumn: null,
        rowsMatched: 0,
        rowsInserted: s2.maxRow,
        rowsDeleted: 0,
        ambiguousRows: 0,
        confidence: "explicit",
      });
      structuralChanges.push({
        id: `sc_added_${s2.name}`,
        kind: "sheet_added",
        sheet: s2.name,
        detail: `New worksheet "${s2.name}" added in revised workbook (${Object.keys(s2.cells).length} cells)`,
        severity: "medium",
      });
    }
  }

  const sheetNameV1ToV2 = new Map<string, string>();
  const rowMapsByV1Sheet = new Map<string, Map<number, number>>();
  const computedAlignments = pairedSheets.map(({ v1Sheet, v2Sheet, mapped }) => {
    sheetNameV1ToV2.set(v1Sheet.name.toUpperCase(), v2Sheet.name);
    const v1ByRow = indexCellsByRow(v1Sheet);
    const v2ByRow = indexCellsByRow(v2Sheet);
    const alignment = alignSheetRows(
      v1ByRow,
      v2ByRow,
      keyColumns[v2Sheet.name],
    );
    rowMapsByV1Sheet.set(v1Sheet.name.toUpperCase(), alignment.v1ToV2Row);
    return { v1Sheet, v2Sheet, mapped, v1ByRow, v2ByRow, alignment };
  });

  const mapV1RefToV2: RefMapper = (sheetName, colNum, rowNum) => {
    const v2Name = sheetNameV1ToV2.get(sheetName.toUpperCase());
    if (!v2Name) return null;
    const rowMap = rowMapsByV1Sheet.get(sheetName.toUpperCase());
    const mappedRow = rowMap?.get(rowNum);
    if (!mappedRow) return null;
    return { sheet: v2Name, col: colNum, row: mappedRow };
  };

  let varCounter = 0;

  for (const {
    v1Sheet,
    v2Sheet,
    mapped,
    v1ByRow,
    v2ByRow,
    alignment,
  } of computedAlignments) {
    sheetAlignments.push({
      v1Sheet: v1Sheet.name,
      v2Sheet: v2Sheet.name,
      status: mapped ? "mapped" : "matched",
      keyColumn: alignment.keyColumn,
      rowsMatched: alignment.pairs.length,
      rowsInserted: alignment.rowsInserted,
      rowsDeleted: alignment.rowsDeleted,
      ambiguousRows: alignment.ambiguousRows,
      confidence: alignment.overallConfidence,
    });

    if (alignment.rowsInserted > 0) {
      structuralChanges.push({
        id: `sc_ins_${v2Sheet.name}`,
        kind: "rows_inserted",
        sheet: v2Sheet.name,
        detail: `${alignment.rowsInserted} new row(s) inserted in "${v2Sheet.name}"`,
        severity: "info",
      });
    }
    if (alignment.rowsDeleted > 0) {
      structuralChanges.push({
        id: `sc_del_${v2Sheet.name}`,
        kind: "rows_deleted",
        sheet: v2Sheet.name,
        detail: `${alignment.rowsDeleted} row(s) removed from "${v2Sheet.name}"`,
        severity: "medium",
      });
    }
    if (alignment.ambiguousRows > 0) {
      diffFindings.push({
        id: `f_ambig_${v2Sheet.name.toLowerCase()}`,
        severity: "medium",
        category: "ambiguous_alignment",
        sheet: v2Sheet.name,
        title: `${alignment.ambiguousRows} ambiguous duplicate row label(s) in "${v2Sheet.name}"`,
        detail: `Duplicate row labels could not be uniquely aligned and are excluded from net material delta until a key column or mapping is confirmed.`,
        disposition: "open",
      });
    }

    for (const pair of alignment.pairs) {
      // Skip row 1 ONLY when row 1 is a text header row
      if (alignment.row1IsHeader && pair.v1Row === 1 && pair.v2Row === 1) continue;

      // Sparse union of populated columns on this aligned row pair (O(cols_in_row), never 1..maxCol)
      const cols = new Set<number>();
      for (const c of v1ByRow.get(pair.v1Row) ?? []) cols.add(c.col);
      for (const c of v2ByRow.get(pair.v2Row) ?? []) cols.add(c.col);
      const sortedCols = [...cols].sort((a, b) => a - b);

      for (const colNum of sortedCols) {
        const colLetter = colIndexToLetter(colNum);
        const addr1 = `${colLetter}${pair.v1Row}`;
        const addr2 = `${colLetter}${pair.v2Row}`;
        const c1: ParsedCell | undefined = v1Sheet.cells[addr1];
        const c2: ParsedCell | undefined = v2Sheet.cells[addr2];
        if (!c1 && !c2) continue;

        const v1Val = c1?.value ?? null;
        const v2Val = c2?.value ?? null;
        const f1 = c1?.formula;
        const f2 = c2?.formula;

        const isFormulaToHardcode = Boolean(
          f1 && !f2 && c2 && c2.type === "number" && !c2.isArrayFormula,
        );

        const formulaEquivalence =
          f1 || f2
            ? classifyFormulaEquivalence(
                f1,
                f2,
                v1Sheet.name,
                v2Sheet.name,
                mapV1RefToV2,
              )
            : undefined;

        const numericBoth =
          typeof v1Val === "number" && typeof v2Val === "number";
        const valuesDiffer = numericBoth
          ? Math.abs(v2Val - v1Val) > 1e-9
          : v1Val !== v2Val;
        const formulaChanged =
          formulaEquivalence === "changed_expression" ||
          formulaEquivalence === "changed_dependency_set" ||
          formulaEquivalence === "indeterminate";

        if (!valuesDiffer && !formulaChanged && !isFormulaToHardcode) continue;

        // Only emit Blocker for formula-to-hardcode on confident alignments (not ambiguous or coordinate_fallback)
        if (isFormulaToHardcode) {
          const isConfident =
            pair.confidence !== "ambiguous" &&
            pair.confidence !== "coordinate_fallback";
          diffFindings.push({
            id: `f_f2h_${v2Sheet.name.toLowerCase()}_${addr2.toLowerCase()}`,
            severity: isConfident ? "blocker" : "medium",
            category: "formula_replaced_by_hardcode",
            sheet: v2Sheet.name,
            cell: addr2,
            title: `Formula replaced by hardcode at ${v2Sheet.name}!${addr2}`,
            detail: `Baseline formula =${f1} (at ${v1Sheet.name}!${addr1}) was overwritten with literal number ${v2Val} in revised workbook (alignment: ${pair.confidence}).`,
            expectedFormula: `=${f1}`,
            cachedValue: v2Val,
            disposition: "open",
          });
        }

        const colHeaderCell = alignment.row1IsHeader
          ? (v2Sheet.cells[`${colLetter}1`] ?? v1Sheet.cells[`${colLetter}1`])
          : undefined;
        const colLabel =
          colHeaderCell?.value !== null && colHeaderCell?.value !== undefined
            ? String(colHeaderCell.value).trim()
            : `Col ${colLetter}`;

        let absDelta: number | null = null;
        let signedDelta: number | null = null;
        let pctDelta: number | null = null;
        let pctDisplay = "Unavailable";
        // Keep isMaterial strictly for numeric movements satisfying the active threshold
        // (formula-only changes & formula-to-hardcode remain visible via formulaEquivalence / isFormulaToHardcode).
        let isMaterial = false;

        if (numericBoth) {
          const calc = computeFinancialVariance(v1Val, v2Val, policy);
          absDelta = calc.absDelta;
          signedDelta = calc.signedDelta;
          pctDelta = calc.pctDelta;
          pctDisplay = calc.pctDisplay;
          isMaterial = calc.isMaterial;
        }

        if (variances.length >= AUDIT_LIMITS.maxVariances) {
          variancesCapped = true;
          continue;
        }

        varCounter += 1;
        variances.push({
          id: `v_${varCounter}`,
          v1Sheet: v1Sheet.name,
          v2Sheet: v2Sheet.name,
          v1Cell: addr1,
          v2Cell: addr2,
          rowLabel: pair.label,
          colLabel,
          alignmentConfidence: pair.confidence,
          v1Value: v1Val,
          v2Value: v2Val,
          v1Formula: f1 ? `=${f1}` : undefined,
          v2Formula: f2 ? `=${f2}` : undefined,
          formulaEquivalence,
          absDelta,
          signedDelta,
          pctDelta,
          pctDisplay,
          isMaterial,
          isFormulaToHardcode,
          note: isFormulaToHardcode
            ? "Formula overwritten by hardcoded value"
            : formulaEquivalence === "changed_dependency_set"
              ? "Formula dependency set changed after row alignment"
              : formulaEquivalence === "indeterminate"
                ? "Formula reference equivalence indeterminate"
                : formulaEquivalence === "structurally_equivalent"
                  ? "Row-shifted formula (structurally equivalent)"
                  : undefined,
        });
      }
    }
  }

  variances.sort((a, b) => {
    if (a.isFormulaToHardcode !== b.isFormulaToHardcode) {
      return a.isFormulaToHardcode ? -1 : 1;
    }
    if (a.isMaterial !== b.isMaterial) return a.isMaterial ? -1 : 1;
    return (b.absDelta ?? 0) - (a.absDelta ?? 0);
  });

  // Compute authoritative netMaterialDelta ONLY over retained, non-ambiguous material variances
  // so server KPI and XLSX SUMIFS recalculation match 100%!
  let netMaterialDelta = 0;
  for (const v of variances) {
    if (
      v.isMaterial &&
      v.alignmentConfidence !== "ambiguous" &&
      typeof v.signedDelta === "number"
    ) {
      netMaterialDelta += v.signedDelta;
    }
  }

  return {
    sheetAlignments,
    variances,
    diffFindings,
    structuralChanges,
    variancesCapped,
    netMaterialDelta,
  };
}
