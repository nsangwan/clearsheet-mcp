import { fail, Fault, type Expr } from "./parser";
import { check, type Value } from "./spec";
type Matrix = { width: number; data: Value[] };
type Result = Value | Matrix;
const matrix = (v: Result): v is Matrix => v !== null && typeof v === "object";
const scalar = (v: Result) => (matrix(v) ? fail() : v);
const list = (v: Result) => (matrix(v) ? v.data : [v]);
const num = (v: Result) => {
  const x = scalar(v);
  return (typeof x === "string" && !x.trim()) || !Number.isFinite(Number(x))
    ? fail()
    : Number(x);
};
const finite = (x: number) => (Number.isFinite(x) ? x : fail("#NUM!"));
const str = (v: Result) =>
  typeof v === "boolean" ? String(v).toUpperCase() : String(scalar(v) ?? "");
const truth = (v: Result) =>
  typeof v === "string"
    ? /^true$/i.test(v)
      ? true
      : /^false$/i.test(v)
        ? false
        : fail()
    : !!scalar(v);
function cmp(a: Value, b: Value): number {
  if (a === null)
    a = typeof b === "string" ? "" : typeof b === "boolean" ? false : 0;
  if (b === null) return -cmp(b, a);
  const rank = (v: Value) =>
    typeof v === "number" ? 0 : typeof v === "string" ? 1 : 2;
  if (rank(a) !== rank(b)) return rank(a) - rank(b);
  if (typeof a === "string") a = a.toUpperCase();
  if (typeof b === "string") b = b.toUpperCase();
  return a === b ? 0 : a < b ? -1 : 1;
}
function compare(op: string, d: number) {
  switch (op) {
    case "=":
      return d === 0;
    case "<>":
      return d !== 0;
    case "<":
      return d < 0;
    case "<=":
      return d <= 0;
    case ">":
      return d > 0;
    case ">=":
      return d >= 0;
    default:
      return fail();
  }
}
// Match Excel wildcards without constructing a regular expression from user data.
function wildcard(pattern: string) {
  check(pattern.length <= 255, "Criterion too long");
  const parts = pattern.toUpperCase().match(/~[~*?]|./gs) ?? [];
  return (value: Value) => {
    if (typeof value !== "string") return false;
    const input = value.toUpperCase();
    let i = 0,
      j = 0,
      star = -1,
      retry = 0;
    while (i < input.length) {
      const p = parts[j];
      if (p === "*") {
        star = j++;
        retry = i;
      } else if (p === "?" || p?.at(-1) === input[i]) {
        j++;
        i++;
      } else if (star !== -1) {
        j = star + 1;
        i = ++retry;
      } else return false;
    }
    while (parts[j] === "*") j++;
    return j === parts.length;
  };
}
function criterion(v: Value) {
  if (typeof v === "boolean") return (x: Value) => x === v;
  const [, op = "=", s] = /^(<=|>=|<>|=|<|>)?(.*)$/s.exec(str(v))!;
  if ((op === "=" || op === "<>") && /[?*~]/.test(s)) {
    const match = wildcard(s);
    return (x: Value) => match(x) === (op === "=");
  }
  const target = s.trim() && Number.isFinite(+s) ? +s : s;
  return (x: Value) => {
    if (
      typeof target === "number" &&
      typeof x === "string" &&
      x.trim() &&
      Number.isFinite(+x)
    )
      x = +x;
    if (typeof target === "number" && typeof x !== "number") return op === "<>";
    return compare(op, cmp(x, target));
  };
}
function lookup(a: Value[], target: Value, mode: number) {
  const match =
    !mode && typeof target === "string" && /[?*~]/.test(target)
      ? wildcard(target)
      : null;
  let found = -1;
  for (let i = 0; i < a.length; i++) {
    const d = cmp(a[i], target);
    if (!mode && (match ? match(a[i]) : d === 0)) return i;
    if (mode && d * mode <= 0) found = i;
  }
  return found < 0 ? fail("#N/A") : found;
}
function irr(data: number[], guess: number) {
  if (!data.some((x) => x < 0) || !data.some((x) => x > 0)) fail("#NUM!");
  let r = guess;
  for (let i = 0; i < 80; i++) {
    let value = 0,
      slope = 0;
    for (const [t, x] of data.entries()) {
      const pv = x / (1 + r) ** t;
      value += pv;
      slope -= (t * pv) / (1 + r);
    }
    if (Math.abs(value) < 1e-9) return r;
    if (!slope) break;
    r -= value / slope;
    if (!Number.isFinite(r) || r <= -1) break;
  }
  return fail("#NUM!");
}
function format(n: number, f: string) {
  if (/^(yyyy-mm-dd|mm\/dd\/yyyy|dd\/mm\/yyyy)$/i.test(f)) {
    const d = new Date((n - 25569) * 86400000);
    if (!Number.isFinite(+d) || n < 61) fail("#NUM!");
    const [y, m, day] = d.toISOString().slice(0, 10).split("-");
    return f
      .toLowerCase()
      .replace("yyyy", y)
      .replace("mm", m)
      .replace("dd", day);
  }
  const m = /^(\$)?(#,##)?0(?:\.(0{1,12}))?(%)?$/.exec(f);
  if (!m) fail();
  const decimals = m[3]?.length ?? 0;
  return (
    (n < 0 ? "-" : "") +
    (m[1] ?? "") +
    (Math.abs(n) * (m[4] ? 100 : 1)).toLocaleString("en-US", {
      useGrouping: !!m[2],
      minimumFractionDigits: decimals,
      maximumFractionDigits: decimals,
    }) +
    (m[4] ?? "")
  );
}
export function evaluate(
  tree: Expr,
  read: (key: string) => Value,
  today: number,
) {
  function run(e: Expr): Result {
    if ("literal" in e) return e.literal;
    if ("ref" in e)
      return e.range
        ? { width: e.ref.width, data: e.ref.keys.map(read) }
        : read(e.ref.keys[0]);
    const { op, args } = e;
    if (op === "IF")
      return truth(run(args[0]))
        ? run(args[1])
        : args[2]
          ? run(args[2])
          : false;
    if (op === "IFERROR") {
      try {
        return run(args[0]);
      } catch (err) {
        if (!(err instanceof Fault)) throw err;
        return run(args[1]);
      }
    }
    const a = args.map(run),
      [x, y] = a,
      n = (i = 0) => num(a[i]),
      flat = () => a.flatMap(list);
    const numbers = (items: Result[]) =>
      items.flatMap((v, i) => {
        if (matrix(v))
          return v.data.filter((q): q is number => typeof q === "number");
        if (
          v === null ||
          ("ref" in args[i + a.length - items.length] && typeof v !== "number")
        )
          return [];
        return [num(v)];
      });
    const table = (v: Result) => (matrix(v) ? v : { width: 1, data: [v] });
    const bounded = (s: string) => {
      check(s.length <= 32767, "Text result too long");
      return s;
    };
    switch (op) {
      case "u+":
        return n();
      case "u-":
        return -n();
      case "%":
        return n() / 100;
      case "+":
        return finite(n() + n(1));
      case "-":
        return finite(n() - n(1));
      case "*":
        return finite(n() * n(1));
      case "/":
        return n(1) === 0 ? fail("#DIV/0!") : finite(n() / n(1));
      case "^":
        if (n() === 0 && n(1) <= 0) fail(n(1) === 0 ? "#NUM!" : "#DIV/0!");
        return finite(n() ** n(1));
      case "&":
        return bounded(str(x) + str(y));
      case "=":
      case "<>":
      case "<":
      case ">":
      case "<=":
      case ">=":
        return compare(op, cmp(scalar(x), scalar(y)));
      case "AND":
        return flat().every(truth);
      case "OR":
        return flat().some(truth);
      case "NOT":
        return !truth(x);
      case "COUNT":
        return flat().filter((v) => typeof v === "number").length;
      case "COUNTA":
        return flat().filter((v) => v !== null).length;
      case "SUM":
      case "MIN":
      case "MAX":
      case "AVERAGE": {
        const data = numbers(a);
        if (!data.length) return op === "AVERAGE" ? fail("#DIV/0!") : 0;
        if (op === "MIN" || op === "MAX")
          return data.reduce((a, b) =>
            op === "MAX" ? Math.max(a, b) : Math.min(a, b),
          );
        return finite(
          data.reduce((s, v) => s + v, 0) /
            (op === "AVERAGE" ? data.length : 1),
        );
      }
      case "SUMIF":
      case "COUNTIF":
      case "SUMIFS": {
        const multi = op === "SUMIFS";
        if (multi && (a.length < 3 || a.length % 2 !== 1)) fail();
        const base = table(multi ? x : (a[2] ?? x));
        const checks: { data: Value[]; test: (v: Value) => boolean }[] = [];
        for (let i = multi ? 1 : 0; i < (multi ? a.length : 2); i += 2) {
          const t = table(a[i]);
          if (t.width !== base.width || t.data.length !== base.data.length)
            fail();
          checks.push({ data: t.data, test: criterion(scalar(a[i + 1])) });
        }
        let sum = 0;
        base.data.forEach((v, i) => {
          if (checks.every((c) => c.test(c.data[i])))
            sum += op === "COUNTIF" ? 1 : typeof v === "number" ? v : 0;
        });
        return finite(sum);
      }
      case "ROUND":
      case "ROUNDUP":
      case "ROUNDDOWN": {
        const factor = 10 ** Math.trunc(n(1)),
          v = Math.abs(n()) * factor;
        return finite(
          (Math.sign(n()) *
            (op === "ROUND"
              ? Math.round(v + Number.EPSILON * v)
              : op === "ROUNDUP"
                ? Math.ceil(v)
                : Math.floor(v))) /
            factor,
        );
      }
      case "ABS":
        return Math.abs(n());
      case "INT":
        return Math.floor(n());
      case "MOD":
        return n(1)
          ? finite(n() - n(1) * Math.floor(n() / n(1)))
          : fail("#DIV/0!");
      case "NPV": {
        const r = n();
        if (r === -1) fail("#DIV/0!");
        return finite(
          numbers(a.slice(1)).reduce(
            (s, v, i) => s + v / (1 + r) ** (i + 1),
            0,
          ),
        );
      }
      case "IRR":
        return irr(numbers([x]), a.length > 1 ? n(1) : 0.1);
      case "PMT": {
        const rate = n(),
          periods = n(1),
          pv = n(2),
          fv = a.length > 3 ? n(3) : 0,
          due = a.length > 4 && n(4) ? 1 : 0;
        if (!periods) fail("#DIV/0!");
        const power = (1 + rate) ** periods;
        return finite(
          rate
            ? (-(pv * power + fv) * rate) / ((power - 1) * (1 + rate * due))
            : -(pv + fv) / periods,
        );
      }
      case "INDEX":
      case "VLOOKUP": {
        const { width, data } = table(op === "INDEX" ? x : y);
        if (
          op === "INDEX" &&
          a.length === 2 &&
          width > 1 &&
          data.length === width
        ) {
          const column = Math.trunc(n(1)) - 1;
          return column < 0 || column >= width ? fail("#REF!") : data[column];
        }
        const row =
          op === "INDEX"
            ? Math.trunc(n(1)) - 1
            : lookup(
                data.filter((_, i) => i % width === 0),
                scalar(x),
                a.length < 4 || truth(a[3]) ? 1 : 0,
              );
        const column = a.length >= 3 ? Math.trunc(n(2)) - 1 : 0;
        if (
          row < 0 ||
          column < 0 ||
          column >= width ||
          row * width >= data.length
        )
          fail("#REF!");
        return data[row * width + column];
      }
      case "MATCH":
        if (matrix(y) && y.width > 1 && y.width < y.data.length) fail("#N/A");
        return lookup(list(y), scalar(x), a.length > 2 ? n(2) : 1) + 1;
      case "LEN":
        return str(x).length;
      case "LEFT":
      case "RIGHT": {
        const k = a.length > 1 ? Math.trunc(n(1)) : 1;
        if (k < 0) fail();
        return op === "LEFT" ? str(x).slice(0, k) : k ? str(x).slice(-k) : "";
      }
      case "CONCAT":
        return flat().reduce<string>((s, v) => bounded(s + str(v)), "");
      case "TEXT":
        return format(n(), str(y));
      case "TODAY":
        return today;
      default:
        return fail("#NAME?");
    }
  }
  return scalar(run(tree)) ?? 0;
}
