import { check, type Spec, type Cell, type Value } from "./spec";
import {
  parse,
  position,
  col,
  fail,
  Fault,
  type Expr,
  type Resolve,
} from "./parser";
import { evaluate } from "./functions";
export { col, position };
export function verify(spec: Spec) {
  const names = new Map<string, string>(),
    cells = new Map<string, Cell>(),
    trees = new Map<string, Expr>(),
    edges = new Map<string, Set<string>>();
  const values = new Map<string, Value>(),
    faults = new Map<string, string>();
  const errors: {
    cell: string;
    formula: string;
    code: string;
    path?: string[];
  }[] = [];
  const today =
    Math.floor((spec.asOf ? Date.parse(spec.asOf) : Date.now()) / 86400000) +
    25569;
  for (const sheet of spec.sheets) {
    const name = sheet.name.toUpperCase();
    check(!names.has(name), "Duplicate sheet name");
    names.set(name, sheet.name);
    function add(addr: string, input: Value | Cell) {
      const key = sheet.name + "!" + addr.toUpperCase();
      check(
        !cells.has(key) && cells.size < 10000,
        "Duplicate cell or more than 10,000 cells",
      );
      const cell =
        input !== null && typeof input === "object"
          ? input
          : typeof input === "string" && input.startsWith("=")
            ? { formula: input }
            : { value: input };
      cells.set(key, cell);
      if (cell.formula === undefined) values.set(key, cell.value ?? null);
    }
    sheet.rows?.forEach((row, i) =>
      row.forEach((v, j) => add(col(j + 1) + (i + 1), v)),
    );
    for (const [addr, v] of Object.entries(sheet.cells ?? {})) {
      try {
        position(addr);
      } catch {
        check(false, "Invalid cell " + addr);
      }
      add(addr, v);
    }
  }
  let budget = 150000;
  const resolve: Resolve = (sheet, start, end) => {
    const name = names.get(sheet.toUpperCase()) ?? fail("#REF!");
    const a = position(start),
      b = end ? position(end) : a;
    const width = Math.abs(b.x - a.x) + 1;
    budget -= width * (Math.abs(b.y - a.y) + 1);
    check(budget >= 0, "Reference limit exceeded");
    const keys = [];
    for (let i = Math.min(a.y, b.y); i <= Math.max(a.y, b.y); i++)
      for (let j = Math.min(a.x, b.x); j <= Math.max(a.x, b.x); j++)
        keys.push(name + "!" + col(j) + i);
    return { keys, width };
  };
  function error(key: string, err: unknown, path?: string[]) {
    if (!(err instanceof Fault)) throw err;
    if (faults.has(key)) return;
    faults.set(key, err.message);
    errors.push({
      cell: key,
      formula: cells.get(key)!.formula!,
      code: err.message,
      path,
    });
  }
  for (const [key, c] of cells) {
    if (c.formula === undefined) continue;
    const deps = new Set<string>();
    edges.set(key, deps);
    check(c.formula.length <= 8192);
    try {
      trees.set(key, parse(c.formula, key.split("!")[0], resolve, deps));
    } catch (err) {
      error(key, err);
    }
  }
  // Iterative DFS keeps long dependency chains off the Worker call stack.
  const done = new Set<string>(),
    order: string[] = [];
  for (const key of edges.keys()) {
    if (done.has(key)) continue;
    const stack: string[] = [],
      active = new Map<string, number>(),
      iters: IterableIterator<string>[] = [];
    function enter(k: string) {
      active.set(k, stack.length);
      stack.push(k);
      iters.push(edges.get(k)!.values());
    }
    enter(key);
    while (stack.length) {
      const dep = iters.at(-1)!.next();
      if (dep.done) {
        const k = stack.pop()!;
        active.delete(k);
        iters.pop();
        done.add(k);
        order.push(k);
      } else if (active.has(dep.value)) {
        const k = dep.value;
        if (!faults.has(k)) {
          const path = [...stack.slice(active.get(k)), k];
          for (const item of path)
            error(
              item,
              new Fault("CS_CIRCULAR_REF"),
              item === k ? path : undefined,
            );
        }
      } else if (edges.has(dep.value) && !done.has(dep.value)) enter(dep.value);
    }
  }
  const read = (key: string) =>
    faults.has(key) ? fail(faults.get(key)) : (values.get(key) ?? null);
  let chars = 0;
  for (const key of order) {
    if (faults.has(key)) continue;
    try {
      const v = evaluate(trees.get(key)!, read, today);
      if (typeof v === "string") {
        chars += v.length;
        check(chars <= 500000, "Calculated text limit exceeded");
      }
      values.set(key, v);
    } catch (err) {
      error(key, err);
    }
  }
  const expression = (text: string) =>
    parse(text, spec.sheets[0].name, resolve);
  const assertions = (spec.assertions ?? []).map((a) => {
    try {
      const tree = expression("cell" in a ? a.cell : a.formula);
      if (
        "cell" in a &&
        (!("ref" in tree) || tree.range || !cells.has(tree.ref.keys[0]))
      )
        fail("#REF!");
      const actual =
        "cell" in a && "ref" in tree
          ? read(tree.ref.keys[0])
          : evaluate(tree, read, today);
      const passed =
        "formula" in a
          ? actual === true
          : typeof actual === "number" && typeof a.equals === "number"
            ? Math.abs(actual - a.equals) <= (a.tolerance ?? 0)
            : actual === a.equals;
      return { ...a, actual, passed };
    } catch (err) {
      if (!(err instanceof Fault)) throw err;
      return { ...a, passed: false, error: err.message };
    }
  });
  const verification = {
    zeroErrorProof: !errors.length && assertions.every((a) => a.passed),
    formulaCount: edges.size,
    cellCount: cells.size,
    sheetCount: names.size,
    errors,
    assertions,
    checksumSha256: null as string | null,
    dependencyGraph: {
      nodes: new Set([
        ...cells.keys(),
        ...[...edges.values()].flatMap((v) => [...v]),
      ]).size,
      edges: [...edges.values()].reduce((n, s) => n + s.size, 0),
    },
  };
  function range(text: string) {
    const tree = expression(text);
    if (!("ref" in tree)) fail("#REF!");
    return { width: tree.ref.width, data: tree.ref.keys.map(read) };
  }
  return {
    verification,
    values: Object.fromEntries(values),
    range,
    cells,
    spec,
  };
}
export type Verified = ReturnType<typeof verify>;
