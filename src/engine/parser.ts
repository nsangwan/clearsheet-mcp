import { check, type Value } from "./spec";
export class Fault extends Error {}
export function fail(code = "#VALUE!"): never {
  throw new Fault(code);
}
export function col(n: number): string {
  return n > 0
    ? col(Math.floor((n - 1) / 26)) + String.fromCharCode(65 + ((n - 1) % 26))
    : "";
}
export function position(addr: string) {
  const m = /^\$?([A-Z]{1,3})\$?([1-9]\d*)$/i.exec(addr);
  if (!m) fail("#REF!");
  let x = 0;
  for (const c of m[1].toUpperCase()) x = x * 26 + c.charCodeAt(0) - 64;
  const y = +m[2];
  if (x > 16384 || y > 1048576) fail("#REF!");
  return { x, y };
}
export type Rect = { keys: string[]; width: number };
export type Resolve = (sheet: string, start: string, end?: string) => Rect;
export type Expr =
  | { literal: Value }
  | { ref: Rect; range: boolean }
  | { op: string; args: Expr[] };
const arity: Record<string, number[]> = {
  SUM: [1, 255],
  MIN: [1, 255],
  MAX: [1, 255],
  AVERAGE: [1, 255],
  COUNT: [1, 255],
  COUNTA: [1, 255],
  CONCAT: [1, 255],
  AND: [1, 255],
  OR: [1, 255],
  NPV: [2, 255],
  SUMIFS: [3, 255],
  IF: [2, 3],
  IFERROR: [2],
  NOT: [1],
  ROUND: [2],
  ROUNDUP: [2],
  ROUNDDOWN: [2],
  ABS: [1],
  INT: [1],
  MOD: [2],
  COUNTIF: [2],
  SUMIF: [2, 3],
  IRR: [1, 2],
  PMT: [3, 5],
  VLOOKUP: [3, 4],
  INDEX: [2, 3],
  MATCH: [2, 3],
  LEN: [1],
  LEFT: [1, 2],
  RIGHT: [1, 2],
  TEXT: [2],
  TODAY: [0],
};
const rank: Record<string, number> = {
  "=": 1,
  "<>": 1,
  "<": 1,
  ">": 1,
  "<=": 1,
  ">=": 1,
  "&": 2,
  "+": 3,
  "-": 3,
  "*": 4,
  "/": 4,
  "^": 5,
};
export function parse(
  source: string,
  sheet: string,
  resolve: Resolve,
  deps = new Set<string>(),
) {
  const lexer =
    /\s*(?:"(?:[^"]|"")*"|'(?:[^']|'')*'|#(?:REF!|DIV\/0!|N\/A|VALUE!|NAME\?|NUM!)|(?:\d+\.?\d*|\.\d+)(?:E[+-]?\d+)?|[\w$.]+|<>|<=|>=|.)/giy;
  const text = source.trim().replace(/^=/, "").trim(),
    tokens: string[] = [];
  while (lexer.lastIndex < text.length) {
    const m = lexer.exec(text);
    if (!m) fail();
    tokens.push(m[0].trim());
    check(tokens.length <= 1024, "Formula token limit exceeded");
  }
  let i = 0;
  const next = () => tokens[i++] ?? fail();
  function eat(s: string) {
    if (tokens[i] !== s) return false;
    i++;
    return true;
  }
  function atom(): Expr {
    let t = next();
    if (t === "(") {
      const a = expr();
      if (!eat(")")) fail();
      return a;
    }
    if (t === "-" || t === "+") return { op: "u" + t, args: [atom()] };
    if (t.startsWith('"')) {
      if (t.length < 2 || !t.endsWith('"')) fail();
      return { literal: t.slice(1, -1).replaceAll('""', '"') };
    }
    let name = sheet;
    if (eat("!")) {
      if (!/^'(?:[^']|'')+'$|^[a-z_][\w.]*$/i.test(t)) fail("#REF!");
      name = t.startsWith("'") ? t.slice(1, -1).replaceAll("''", "'") : t;
      t = next();
    } else {
      if (t.startsWith("#")) fail(t.toUpperCase());
      if (/^[\d.]/.test(t))
        return { literal: Number.isFinite(+t) ? +t : fail("#NUM!") };
      if (/^true$|^false$/i.test(t))
        return { literal: t.toUpperCase() === "TRUE" };
      if (eat("(")) {
        const args: Expr[] = [];
        if (!eat(")")) {
          do {
            args.push(expr());
          } while (eat(","));
          if (!eat(")")) fail();
        }
        const op = t.toUpperCase();
        if (!Object.hasOwn(arity, op)) fail("#NAME?");
        const [min, max = min] = arity[op];
        if (
          args.length < min ||
          args.length > max ||
          (op === "SUMIFS" && args.length % 2 === 0)
        )
          fail();
        return { op, args };
      }
      if (!/^\$?[a-z]+\$?\d+$/i.test(t)) fail("#NAME?");
    }
    const end = eat(":") ? next() : undefined;
    const ref = resolve(name, t, end);
    for (const k of ref.keys) deps.add(k);
    return { ref, range: end !== undefined };
  }
  function expr(min = 1): Expr {
    let a = atom();
    while (eat("%")) a = { op: "%", args: [a] };
    while (Object.hasOwn(rank, tokens[i]) && rank[tokens[i]] >= min) {
      const op = next();
      a = { op, args: [a, expr(rank[op] + 1)] };
    }
    return a;
  }
  const tree = expr();
  if (i !== tokens.length) fail();
  return tree;
}
