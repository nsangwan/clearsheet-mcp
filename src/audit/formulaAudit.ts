import {
  AUDIT_LIMITS,
  type AuditFinding,
  type EvaluationCoverage,
  type ParsedCell,
  type ParsedSheet,
  type ParsedWorkbook,
  type StructuralChange,
} from "./types";
import { evaluateWorkbookForAudit } from "./auditEvaluator";
import { inspectFormulaTraits, toR1C1Shape } from "./formulaTokenizer";

export type SingleWorkbookAuditResult = {
  findings: AuditFinding[];
  structuralChanges: StructuralChange[];
  coverage: EvaluationCoverage;
  findingsCapped: boolean;
};

function valuesMatch(a: unknown, b: unknown): boolean {
  if (typeof a === "number" && typeof b === "number") {
    const tol = Math.max(1e-4, 1e-6 * Math.abs(b));
    return Math.abs(a - b) <= tol;
  }
  return a === b;
}

function makeFindingId(
  category: string,
  sheet: string,
  cell?: string,
): string {
  const base = `${category}:${sheet}:${cell ?? "sheet"}`.toLowerCase();
  let h = 2166136261;
  for (let i = 0; i < base.length; i++) {
    h ^= base.charCodeAt(i);
    h = Math.imul(h, 16777619);
  }
  return `f_${(h >>> 0).toString(16).padStart(8, "0")}`;
}

/**
 * Scan contiguous runs (length >= 4, breaking on empty cells, excluding opening cell
 * and array formulas) along rows and columns to flag suspected hardcoded overrides
 * inside an otherwise consistent (>= 75% identical R1C1 shape) formula series.
 */
function detectHardcodedOverrides(
  sheet: ParsedSheet,
  addFinding: (f: AuditFinding) => void,
): void {
  const flaggedCells = new Set<string>();

  const scanSequence = (
    axis: "row" | "column",
    cells: Array<ParsedCell | undefined>,
  ) => {
    // Split into contiguous non-blank runs
    let start = 0;
    while (start < cells.length) {
      while (start < cells.length && !cells[start]) start++;
      if (start >= cells.length) break;
      let end = start;
      while (end < cells.length && cells[end]) end++;

      const run = cells.slice(start, end) as ParsedCell[];
      // Only consider numeric/formula runs of length >= 4
      const numericOrFormula = run.filter(
        (c) =>
          !c.isArrayFormula &&
          (c.formula !== undefined || c.type === "number"),
      );
      if (numericOrFormula.length >= 4) {
        const shapeCounts = new Map<string, { count: number; sample: string }>();
        let formulaCount = 0;
        for (const c of numericOrFormula) {
          if (c.formula !== undefined) {
            formulaCount += 1;
            const shape = toR1C1Shape(c.formula, c.col, c.row);
            const cur = shapeCounts.get(shape);
            if (cur) cur.count += 1;
            else shapeCounts.set(shape, { count: 1, sample: c.formula });
          }
        }
        // Find dominant formula shape
        let topShape = "";
        let topCount = 0;
        let sampleFormula = "";
        for (const [shape, info] of shapeCounts) {
          if (info.count > topCount) {
            topShape = shape;
            topCount = info.count;
            sampleFormula = info.sample;
          }
        }
        const ratio = topCount / numericOrFormula.length;
        if (topShape && formulaCount >= 3 && ratio >= 0.75) {
          // Determine dominant non-general format of the formula series
          const formulaFormats = new Set(
            numericOrFormula
              .filter((c) => c.formula !== undefined && c.formatKind !== "general")
              .map((c) => c.formatKind),
          );
          // Skip index 0 of the run (opening balance / initial assumption often lives in first column/row)
          for (let i = 1; i < numericOrFormula.length; i++) {
            const c = numericOrFormula[i];
            if (c.formula === undefined && c.type === "number") {
              // Enforce compatible number format when both sides declare a specific format
              if (
                formulaFormats.size > 0 &&
                c.formatKind !== "general" &&
                !formulaFormats.has(c.formatKind)
              ) {
                continue;
              }
              if (flaggedCells.has(c.addr)) continue;
              flaggedCells.add(c.addr);
              const pct = Math.round(ratio * 100);
              addFinding({
                id: makeFindingId("suspected_hardcoded_override", sheet.name, c.addr),
                severity: "high",
                category: "suspected_hardcoded_override",
                sheet: sheet.name,
                cell: c.addr,
                title: `Suspected hardcoded override at ${sheet.name}!${c.addr}`,
                detail: `Literal value ${c.value} interrupts a ${numericOrFormula.length}-cell ${axis} formula series (${pct}% consistent formula pattern, e.g. =${sampleFormula}).`,
                expectedFormula: `=${sampleFormula}`,
                cachedValue: c.value,
                confidence: Number(ratio.toFixed(2)),
                disposition: "open",
              });
            }
          }
        }
      }

      start = end + 1;
    }
  };

  // Sparse grouping — works for any row/column index without silent cutoffs
  const byRow = new Map<number, Map<number, ParsedCell>>();
  const byCol = new Map<number, Map<number, ParsedCell>>();
  for (const c of Object.values(sheet.cells)) {
    let rMap = byRow.get(c.row);
    if (!rMap) {
      rMap = new Map();
      byRow.set(c.row, rMap);
    }
    rMap.set(c.col, c);

    let cMap = byCol.get(c.col);
    if (!cMap) {
      cMap = new Map();
      byCol.set(c.col, cMap);
    }
    cMap.set(c.row, c);
  }

  for (const rMap of byRow.values()) {
    if (rMap.size < 4) continue;
    const cols = [...rMap.keys()].sort((a, b) => a - b);
    // Split into contiguous column runs without allocating sparse gaps
    let run: ParsedCell[] = [rMap.get(cols[0])!];
    for (let i = 1; i < cols.length; i++) {
      if (cols[i] === cols[i - 1] + 1) {
        run.push(rMap.get(cols[i])!);
      } else {
        if (run.length >= 4) scanSequence("row", run);
        run = [rMap.get(cols[i])!];
      }
    }
    if (run.length >= 4) scanSequence("row", run);
  }

  for (const cMap of byCol.values()) {
    if (cMap.size < 4) continue;
    const rows = [...cMap.keys()].sort((a, b) => a - b);
    let run: ParsedCell[] = [cMap.get(rows[0])!];
    for (let i = 1; i < rows.length; i++) {
      if (rows[i] === rows[i - 1] + 1) {
        run.push(cMap.get(rows[i])!);
      } else {
        if (run.length >= 4) scanSequence("column", run);
        run = [cMap.get(rows[i])!];
      }
    }
    if (run.length >= 4) scanSequence("column", run);
  }
}

export function auditWorkbook(wb: ParsedWorkbook): SingleWorkbookAuditResult {
  const evalReport = evaluateWorkbookForAudit(wb);
  const findings: AuditFinding[] = [];
  const structuralChanges: StructuralChange[] = [];
  let findingsCapped = false;

  const SEV_RANK: Record<AuditFinding["severity"], number> = {
    blocker: 4,
    high: 3,
    medium: 2,
    info: 1,
  };

  // Priority-preserving findings cap: never drop a blocker because of earlier info/medium findings!
  const addFinding = (f: AuditFinding) => {
    if (findings.length < AUDIT_LIMITS.maxFindings) {
      findings.push(f);
      return;
    }
    findingsCapped = true;
    const fRank = SEV_RANK[f.severity];
    let lowestIdx = -1;
    let lowestRank = fRank;
    for (let i = findings.length - 1; i >= 0; i--) {
      const r = SEV_RANK[findings[i].severity];
      if (r < lowestRank) {
        lowestRank = r;
        lowestIdx = i;
        if (lowestRank === 1) break;
      }
    }
    if (lowestIdx !== -1) {
      findings[lowestIdx] = f;
    }
  };

  if (wb.date1904) {
    addFinding({
      id: makeFindingId("date_epoch_1904", wb.fileName),
      severity: "info",
      category: "date_epoch_1904",
      sheet: wb.sheets[0]?.name ?? "Workbook",
      title: "Workbook uses 1904 date system",
      detail:
        "workbookPr date1904=\"1\" is enabled (4 years + 1 day offset vs standard 1900 Excel dates).",
      disposition: "open",
    });
  }

  for (const ext of wb.externalLinks) {
    addFinding({
      id: makeFindingId("external_link", "Workbook", ext),
      severity: "high",
      category: "external_link",
      sheet: "Workbook",
      title: `External workbook link: ${ext}`,
      detail: `Workbook declares an external relationship to "${ext}". Values may break or go stale when opened on another machine.`,
      disposition: "open",
    });
  }

  for (const sheet of wb.sheets) {
    // Hidden / veryHidden sheet checks
    if (sheet.visibility !== "visible") {
      const formulaCount = Object.values(sheet.cells).filter(
        (c) => c.formula !== undefined,
      ).length;
      const cellCount = Object.keys(sheet.cells).length;
      const severity =
        sheet.visibility === "veryHidden" || formulaCount > 0 ? "medium" : "info";
      addFinding({
        id: makeFindingId("hidden_sheet", sheet.name),
        severity,
        category: "hidden_sheet",
        sheet: sheet.name,
        title: `${sheet.visibility === "veryHidden" ? "VeryHidden" : "Hidden"} worksheet "${sheet.name}"`,
        detail: `Worksheet "${sheet.name}" is ${sheet.visibility} with ${cellCount} populated cells and ${formulaCount} formulas.`,
        disposition: "open",
      });
      structuralChanges.push({
        id: `sc_hidden_${sheet.name}`,
        kind:
          sheet.visibility === "veryHidden"
            ? "very_hidden_sheet"
            : "hidden_sheet",
        sheet: sheet.name,
        detail: `${sheet.visibility} tab (${cellCount} cells, ${formulaCount} formulas)`,
        severity,
      });
    }

    // Merged cell formula hazards (index formula cells by row once to avoid O(merges * cells))
    if (sheet.mergedRanges.length > 0) {
      const formulaCells = Object.values(sheet.cells).filter(
        (c) => c.formula !== undefined,
      );
      if (formulaCells.length > 0) {
        const formulasByRow = new Map<number, ParsedCell[]>();
        for (const fc of formulaCells) {
          let arr = formulasByRow.get(fc.row);
          if (!arr) {
            arr = [];
            formulasByRow.set(fc.row, arr);
          }
          arr.push(fc);
        }
        const formulaRowsSorted = [...formulasByRow.keys()].sort((a, b) => a - b);
        const lowerBound = (target: number) => {
          let lo = 0;
          let hi = formulaRowsSorted.length;
          while (lo < hi) {
            const mid = (lo + hi) >> 1;
            if (formulaRowsSorted[mid] < target) lo = mid + 1;
            else hi = mid;
          }
          return lo;
        };
        for (const mr of sheet.mergedRanges) {
          let hasFormulaInside = false;
          for (
            let idx = lowerBound(mr.startRow);
            idx < formulaRowsSorted.length &&
            formulaRowsSorted[idx] <= mr.endRow &&
            !hasFormulaInside;
            idx++
          ) {
            const rowFormulas = formulasByRow.get(formulaRowsSorted[idx])!;
            for (const cell of rowFormulas) {
              if (cell.col >= mr.startCol && cell.col <= mr.endCol) {
                hasFormulaInside = true;
                break;
              }
            }
          }
          if (hasFormulaInside) {
            addFinding({
              id: makeFindingId("merged_formula_hazard", sheet.name, mr.ref),
              severity: "medium",
              category: "merged_formula_hazard",
              sheet: sheet.name,
              cell: mr.ref,
              title: `Formula inside merged range ${sheet.name}!${mr.ref}`,
              detail: `Merged range ${mr.ref} contains an active formula, which can break sorting, copying, and SUM range alignment.`,
              disposition: "open",
            });
            structuralChanges.push({
              id: `sc_merge_${sheet.name}_${mr.ref}`,
              kind: "merged_formula_hazard",
              sheet: sheet.name,
              detail: `Merged range ${mr.ref} contains a formula`,
              severity: "medium",
            });
          }
        }
      }
    }

    for (const cell of Object.values(sheet.cells)) {
      const key = `${sheet.name}!${cell.addr}`;
      const outcome = evalReport.outcomes.get(key);

      // Cached Excel error on cell
      if (cell.type === "error" && cell.errorCode) {
        addFinding({
          id: makeFindingId("cached_excel_error", sheet.name, cell.addr),
          severity: "blocker",
          category: "cached_excel_error",
          sheet: sheet.name,
          cell: cell.addr,
          title: `${cell.errorCode} error at ${sheet.name}!${cell.addr}`,
          detail: cell.formula
            ? `Formula =${cell.formula} evaluates to ${cell.errorCode}.`
            : `Cell stores Excel error ${cell.errorCode}.`,
          formula: cell.formula ? `=${cell.formula}` : undefined,
          cachedValue: cell.errorCode,
          disposition: "open",
        });
        continue;
      }

      if (cell.formula === undefined) continue;

      const traits = inspectFormulaTraits(cell.formula);

      if (traits.hasExternalLink) {
        addFinding({
          id: makeFindingId("external_link", sheet.name, cell.addr),
          severity: "high",
          category: "external_link",
          sheet: sheet.name,
          cell: cell.addr,
          title: `External workbook reference at ${sheet.name}!${cell.addr}`,
          detail: `Formula =${cell.formula} references an external workbook.`,
          formula: `=${cell.formula}`,
          cachedValue: cell.cachedValue,
          disposition: "open",
        });
      }

      if (traits.hasPlugLiteral) {
        addFinding({
          id: makeFindingId("formula_plug", sheet.name, cell.addr),
          severity: "high",
          category: "formula_plug",
          sheet: sheet.name,
          cell: cell.addr,
          title: `Hardcoded numeric plug in formula at ${sheet.name}!${cell.addr}`,
          detail: `Formula =${cell.formula} adds or subtracts a literal constant on top of an aggregation.`,
          formula: `=${cell.formula}`,
          cachedValue: cell.cachedValue,
          disposition: "open",
        });
      }

      if (!cell.hasCachedValue) {
        addFinding({
          id: makeFindingId("cache_unavailable", sheet.name, cell.addr),
          severity: "medium",
          category: "cache_unavailable",
          sheet: sheet.name,
          cell: cell.addr,
          title: `Uncached formula value at ${sheet.name}!${cell.addr}`,
          detail: `Formula =${cell.formula} has no cached <v> value in the .xlsx XML; downstream viewers and BI tools will see blank/0 until recalculated.`,
          formula: `=${cell.formula}`,
          evaluatedValue:
            outcome?.status === "verified" ? outcome.value : undefined,
          disposition: "open",
        });
      }

      if (outcome?.status === "excel_error") {
        if (outcome.errorCode === "CS_CIRCULAR_REF") {
          addFinding({
            id: makeFindingId("circular_ref", sheet.name, cell.addr),
            severity: wb.iterate ? "medium" : "blocker",
            category: "circular_ref",
            sheet: sheet.name,
            cell: cell.addr,
            title: `Circular reference at ${sheet.name}!${cell.addr}`,
            detail: wb.iterate
              ? `Circular dependency detected with iterative calculation enabled: ${(outcome.cyclePath ?? [key]).join(" -> ")}.`
              : `Circular dependency detected: ${(outcome.cyclePath ?? [key]).join(" -> ")}.`,
            formula: `=${cell.formula}`,
            disposition: "open",
          });
        } else {
          addFinding({
            id: makeFindingId("cached_excel_error", sheet.name, cell.addr),
            severity: "blocker",
            category: "cached_excel_error",
            sheet: sheet.name,
            cell: cell.addr,
            title: `${outcome.errorCode} error at ${sheet.name}!${cell.addr}`,
            detail: `Formula =${cell.formula} evaluates to ${outcome.errorCode}.`,
            formula: `=${cell.formula}`,
            cachedValue: cell.cachedValue,
            disposition: "open",
          });
        }
      } else if (
        outcome?.status === "verified" &&
        cell.hasCachedValue &&
        outcome.value !== undefined &&
        !valuesMatch(cell.cachedValue, outcome.value)
      ) {
        addFinding({
          id: makeFindingId("stale_cache", sheet.name, cell.addr),
          severity: "medium",
          category: "stale_cache",
          sheet: sheet.name,
          cell: cell.addr,
          title: `Stale cached value at ${sheet.name}!${cell.addr}`,
          detail: `Cached value (${String(cell.cachedValue)}) differs from evaluated result (${String(outcome.value)}) for =${cell.formula}${wb.calcMode === "manual" ? " (workbook calculation mode is manual)" : ""}.`,
          formula: `=${cell.formula}`,
          cachedValue: cell.cachedValue,
          evaluatedValue: outcome.value,
          disposition: "open",
        });
      }
    }

    detectHardcodedOverrides(sheet, addFinding);
  }

  return {
    findings,
    structuralChanges,
    coverage: evalReport.coverage,
    findingsCapped,
  };
}
