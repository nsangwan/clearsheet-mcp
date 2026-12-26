import {
  parse as parseEngineFormula,
  position,
  col,
  fail,
  Fault,
  type Expr,
  type Resolve,
} from "../engine/parser";
import { evaluate as evaluateEngineExpr } from "../engine/functions";
import {
  AUDIT_LIMITS,
  type EvaluationCoverage,
  type EvaluationStatus,
  type ParsedCell,
  type ParsedWorkbook,
  type ScalarValue,
} from "./types";
import { inspectFormulaTraits } from "./formulaTokenizer";

export type CellEvalOutcome = {
  status: EvaluationStatus;
  value?: ScalarValue;
  errorCode?: string;
  cyclePath?: string[];
};

export type WorkbookEvalReport = {
  outcomes: Map<string, CellEvalOutcome>; // keyed by "SheetName!A1"
  coverage: EvaluationCoverage;
};

const SUPPORTED_ENGINE_FUNCTIONS = new Set([
  "SUM",
  "MIN",
  "MAX",
  "AVERAGE",
  "COUNT",
  "COUNTA",
  "CONCAT",
  "AND",
  "OR",
  "NPV",
  "SUMIFS",
  "IF",
  "IFERROR",
  "NOT",
  "ROUND",
  "ROUNDUP",
  "ROUNDDOWN",
  "ABS",
  "INT",
  "MOD",
  "COUNTIF",
  "SUMIF",
  "IRR",
  "PMT",
  "VLOOKUP",
  "INDEX",
  "MATCH",
  "LEN",
  "LEFT",
  "RIGHT",
  "TEXT",
  "TODAY",
]);

/**
 * Bounded audit evaluation adapter that classifies every formula cell with an explicit
 * EvaluationStatus without altering the compiler's src/engine/evaluator.ts.
 * Unsupported Excel functions never produce false #NAME? blockers.
 */
export function evaluateWorkbookForAudit(
  wb: ParsedWorkbook,
): WorkbookEvalReport {
  const outcomes = new Map<string, CellEvalOutcome>();
  const sheetNameByUpper = new Map<string, string>();
  const cellMap = new Map<string, ParsedCell>();
  const formulaKeys: string[] = [];

  for (const sheet of wb.sheets) {
    sheetNameByUpper.set(sheet.name.toUpperCase(), sheet.name);
    for (const [addr, cell] of Object.entries(sheet.cells)) {
      const key = `${sheet.name}!${addr}`;
      cellMap.set(key, cell);
      if (cell.formula !== undefined) {
        formulaKeys.push(key);
      }
    }
  }

  const trees = new Map<string, Expr>();
  const edges = new Map<string, Set<string>>();
  let refBudget = AUDIT_LIMITS.maxExpandedRefs;
  let evaluatedFormulas = 0;

  // Epoch-aware TODAY serial
  const epochOffsetDays = wb.date1904 ? 24107 : 25569;
  const todaySerial = Math.floor(Date.now() / 86400000) + epochOffsetDays;

  const resolve: Resolve = (sheet, start, end) => {
    const resolvedSheet = sheetNameByUpper.get(sheet.toUpperCase());
    if (!resolvedSheet) fail("#REF!");
    const a = position(start);
    const b = end ? position(end) : a;
    const width = Math.abs(b.x - a.x) + 1;
    const count = width * (Math.abs(b.y - a.y) + 1);
    refBudget -= count;
    if (refBudget < 0) throw new Error("__BUDGET_EXCEEDED__");
    const keys: string[] = [];
    for (let y = Math.min(a.y, b.y); y <= Math.max(a.y, b.y); y++) {
      for (let x = Math.min(a.x, b.x); x <= Math.max(a.x, b.x); x++) {
        keys.push(`${resolvedSheet}!${col(x)}${y}`);
      }
    }
    return { keys, width };
  };

  for (const key of formulaKeys) {
    const cell = cellMap.get(key)!;
    const formula = cell.formula!;

    if (cell.type === "error" && cell.errorCode) {
      outcomes.set(key, { status: "excel_error", errorCode: cell.errorCode });
      continue;
    }

    const traits = inspectFormulaTraits(formula);
    if (traits.hasExternalLink) {
      outcomes.set(key, { status: "external_dependency" });
      continue;
    }
    if (traits.hasVolatile) {
      outcomes.set(key, { status: "volatile" });
      continue;
    }
    if (
      traits.hasStructuredRef ||
      cell.isArrayFormula ||
      traits.functions.some((fn) => !SUPPORTED_ENGINE_FUNCTIONS.has(fn))
    ) {
      outcomes.set(key, { status: "unsupported" });
      continue;
    }

    evaluatedFormulas += 1;
    if (evaluatedFormulas > AUDIT_LIMITS.maxEvaluatedFormulas) {
      outcomes.set(key, { status: "budget_exceeded" });
      continue;
    }

    const sheetName = key.slice(0, key.indexOf("!"));
    const deps = new Set<string>();
    try {
      const expr = parseEngineFormula(formula, sheetName, resolve, deps);
      trees.set(key, expr);
      edges.set(key, deps);
    } catch (err) {
      if (err instanceof Error && err.message === "__BUDGET_EXCEEDED__") {
        outcomes.set(key, { status: "budget_exceeded" });
      } else {
        // Any expression the subset parser cannot parse (e.g. full-row refs SUM(1:1),
        // literal error args inside IFERROR(#N/A,0), named ranges, modern syntax)
        // is classified as unsupported rather than a fabricated Excel error blocker.
        outcomes.set(key, { status: "unsupported" });
      }
    }
  }

  // Iterative topological sort + cycle detection
  const done = new Set<string>();
  const order: string[] = [];

  for (const key of edges.keys()) {
    if (done.has(key)) continue;
    const stack: string[] = [];
    const active = new Map<string, number>();
    const iters: IterableIterator<string>[] = [];

    const enter = (k: string) => {
      active.set(k, stack.length);
      stack.push(k);
      iters.push(edges.get(k)!.values());
    };

    enter(key);
    while (stack.length > 0) {
      const next = iters[iters.length - 1].next();
      if (next.done) {
        const k = stack.pop()!;
        active.delete(k);
        iters.pop();
        done.add(k);
        order.push(k);
      } else if (active.has(next.value)) {
        const startIdx = active.get(next.value)!;
        const cyclePath = [...stack.slice(startIdx), next.value];
        for (const item of cyclePath) {
          if (!outcomes.has(item)) {
            outcomes.set(item, {
              status: "excel_error",
              errorCode: "CS_CIRCULAR_REF",
              cyclePath: item === next.value ? cyclePath : undefined,
            });
          }
        }
      } else if (edges.has(next.value) && !done.has(next.value)) {
        enter(next.value);
      }
    }
  }

  const computedValues = new Map<string, ScalarValue>();
  let calcChars = 0;

  for (const key of order) {
    if (outcomes.has(key)) continue;
    const deps = edges.get(key)!;

    // Inherit unsupported / external / volatile / budget status from any dependency
    let inherited: EvaluationStatus | null = null;
    for (const dep of deps) {
      const depOut = outcomes.get(dep);
      if (!depOut) continue;
      if (depOut.status === "external_dependency") {
        inherited = "external_dependency";
        break;
      }
      if (
        depOut.status === "unsupported" ||
        depOut.status === "unsupported_dependency"
      ) {
        inherited = "unsupported_dependency";
      } else if (depOut.status === "volatile" && !inherited) {
        inherited = "volatile";
      } else if (depOut.status === "budget_exceeded" && !inherited) {
        inherited = "budget_exceeded";
      }
    }
    if (inherited) {
      outcomes.set(key, { status: inherited });
      continue;
    }

    const read = (k: string): ScalarValue => {
      const o = outcomes.get(k);
      if (o?.status === "excel_error") fail(o.errorCode ?? "#VALUE!");
      if (computedValues.has(k)) return computedValues.get(k) ?? null;
      const c = cellMap.get(k);
      if (!c) return null;
      if (c.type === "error") fail(c.errorCode ?? "#VALUE!");
      return c.value;
    };

    try {
      const val = evaluateEngineExpr(trees.get(key)!, read, todaySerial);
      if (typeof val === "string") {
        calcChars += val.length;
        if (calcChars > AUDIT_LIMITS.maxCalculatedTextChars) {
          outcomes.set(key, { status: "budget_exceeded" });
          continue;
        }
      }
      computedValues.set(key, val);
      outcomes.set(key, { status: "verified", value: val });
    } catch (err) {
      if (err instanceof Fault) {
        outcomes.set(key, { status: "excel_error", errorCode: err.message });
      } else {
        outcomes.set(key, { status: "evaluation_error" });
      }
    }
  }

  const coverage: EvaluationCoverage = {
    totalFormulas: formulaKeys.length,
    verifiedCount: 0,
    unsupportedCount: 0,
    unsupportedDependencyCount: 0,
    externalCount: 0,
    volatileCount: 0,
    budgetExceededCount: 0,
    excelErrorCount: 0,
    evaluationErrorCount: 0,
  };

  for (const o of outcomes.values()) {
    switch (o.status) {
      case "verified":
        coverage.verifiedCount += 1;
        break;
      case "unsupported":
        coverage.unsupportedCount += 1;
        break;
      case "unsupported_dependency":
        coverage.unsupportedDependencyCount += 1;
        break;
      case "external_dependency":
        coverage.externalCount += 1;
        break;
      case "volatile":
        coverage.volatileCount += 1;
        break;
      case "budget_exceeded":
        coverage.budgetExceededCount += 1;
        break;
      case "excel_error":
        coverage.excelErrorCount += 1;
        break;
      case "evaluation_error":
        coverage.evaluationErrorCount += 1;
        break;
    }
  }

  return { outcomes, coverage };
}
