import { it, expect } from "vitest";
import { verify } from "../src/engine/evaluator";
import { workbook } from "../src/engine/spec";
import { writeXlsx } from "../src/engine/xlsxWriter";
import { XMLParser, XMLValidator } from "fast-xml-parser";
import { unzipSync, strFromU8 } from "fflate";
import { render } from "../src/engine/chartRenderer";
import sample from "../public/sample.json";
const inputs = {
  name: "Revenue Summary",
  rows: [
    ["A", 10, 1],
    ["B", 20, 1],
    ["A", 30, 2],
  ],
};
it.each([
  ['COUNTIF(A1:A3,"A*")', 2],
  ["INDEX(A1:C1,2)", 10],
  ["SUM(A1,B1)", 10],
  ["SUM(B1:B3)", 60],
  ["AVERAGE(B1:B3)", 20],
  ["MIN(B1:B3)", 10],
  ["MAX(B1:B3)", 30],
  ["COUNT(A1:B3)", 3],
  ["COUNTA(A1:B3)", 6],
  ['COUNTIF(A1:A3,"A")', 2],
  ['SUMIF(A1:A3,"A",B1:B3)', 40],
  ['SUMIFS(B1:B3,A1:A3,"A",C1:C3,">1")', 30],
  ["IF(AND(B1<>B2,OR(FALSE,B2>=20),NOT(B2<0)),42,1/0)", 42],
  ["IFERROR(1/0,5)", 5],
  ["ROUND(-1.235,2)", -1.24],
  ["ROUNDUP(-2.41,1)", -2.5],
  ["ROUNDDOWN(11.999,2)", 11.99],
  ["ABS(-2)", 2],
  ["INT(-2.5)", -3],
  ["MOD(-7,3)", 2],
  ["NPV(0.1,B1:B3)", 48.15927873779113],
  ["IRR(E1:E2)", 0.1],
  ["PMT(0.01,12,1000)", -88.84878867834],
  ['VLOOKUP("B",A1:B3,2,FALSE)', 20],
  ['INDEX(B1:B3,MATCH("B",A1:A3,0))', 20],
  ['CONCAT(LEFT("ABC",2),RIGHT("xy",1))&LEN("abc")', "ABy3"],
  ['TEXT(1234.56,"$#,##0.00")', "$1,234.56"],
  ['TEXT(TODAY(),"yyyy-mm-dd")', "2026-01-01"],
  ["-2^2+3*4/2", 10],
  ["SUM('Revenue Summary'!$B$1:$B$3)+Sheet2!A1", 64],
] as const)("evaluates %s", (formula, expected) => {
  const v = verify({
    asOf: "2026-01-01",
    sheets: [
      { ...inputs, cells: { D1: { formula }, E1: -100, E2: 110 } },
      { name: "Sheet2", rows: [[4]] },
    ],
  });
  expect(v.verification.errors).toEqual([]);
  const actual = v.values["Revenue Summary!D1"];
  if (typeof expected === "number") expect(actual).toBeCloseTo(expected, 8);
  else expect(actual).toBe(expected);
});
it("orders cross-sheet dependencies, counts distinct edges, and reconciles with tolerance", () => {
  const book = verify({
    sheets: [
      { name: "A", cells: { B1: "=B!A1+B!A1" } },
      { name: "B", cells: { A1: "=B2*2", B2: 2 } },
    ],
    assertions: [{ label: "OK", cell: "A!B1", equals: 8.001, tolerance: 0.01 }],
  });
  expect(book.verification).toMatchObject({
    zeroErrorProof: true,
    dependencyGraph: { nodes: 3, edges: 2 },
    assertions: [{ actual: 8, passed: true }],
  });
});
it("detects cross-sheet cycles even in a skipped branch", () => {
  const v = verify({
    sheets: [
      { name: "A", cells: { A1: "=IF(FALSE,B!B2,2)" } },
      { name: "B", cells: { B2: "=SUM(A!A1:A3)" } },
    ],
  });
  expect(v.verification.errors[0]).toMatchObject({
    code: "CS_CIRCULAR_REF",
    path: ["A!A1", "B!B2", "A!A1"],
  });
});
it("writes a deterministic OOXML package with correct formula caches and cell types", () => {
  const book = verify({
    sheets: [
      {
        name: "A&B",
        header: true,
        autoFilter: true,
        columnWidths: [22],
        rows: [
          ["Sales", "Test", "Text"],
          [{ formula: "1+1", format: "currency" }, "=A2<3", '="a&b"'],
        ],
      },
      { name: "Other", cells: { C5: "='A&B'!A2*5" } },
    ],
  });
  const bytes = writeXlsx(book);
  expect(bytes).toEqual(writeXlsx(book));
  const files = unzipSync(bytes);
  expect(Object.keys(files).sort()).toEqual([
    "[Content_Types].xml",
    "_rels/.rels",
    "xl/_rels/workbook.xml.rels",
    "xl/styles.xml",
    "xl/workbook.xml",
    "xl/worksheets/sheet1.xml",
    "xl/worksheets/sheet2.xml",
  ]);
  const formulas = [];
  for (const [path, data] of Object.entries(files)) {
    const xml = strFromU8(data);
    expect(XMLValidator.validate(xml)).toBe(true);
    if (!path.startsWith("xl/worksheets/")) continue;
    const sheet = new XMLParser({
      ignoreAttributes: false,
      parseTagValue: false,
      isArray: (n) => n === "row" || n === "c",
    }).parse(xml).worksheet;
    if (path.endsWith("1.xml")) {
      expect(sheet.autoFilter["@_ref"]).toBe("A1:C2");
      expect(sheet.cols.col["@_width"]).toBe("22");
    }
    for (const row of sheet.sheetData.row)
      for (const c of row.c) if (c.f) formulas.push([c.f, c.v, c["@_t"]]);
  }
  expect(formulas).toEqual([
    ["1+1", "2", "n"],
    ["A2<3", "1", "b"],
    ['"a&b"', "a&b", "str"],
    ["'A&B'!A2*5", "10", "n"],
  ]);
});
it.each(["bar", "line", "stacked_bar", "kpi_cards"] as const)(
  "renders well-formed deterministic %s SVG",
  (type) => {
    const draw = () =>
      render({
        type,
        title: "A < B",
        labels: ["Jan", "Feb"],
        series: [
          { name: "P&L", values: [13, -45] },
          { name: "Other", values: [2, 4] },
        ],
      });
    const svg = draw();
    expect(XMLValidator.validate(svg)).toBe(true);
    expect(svg).toBe(draw());
    for (const expected of ["<svg", "P&amp;L", "A &lt; B", "Jan", "-45"])
      expect(svg).toContain(expected);
  },
);
it("renders evaluated range values", () => {
  const book = verify(workbook.parse(sample));
  const svg = render({ type: "bar", range: "Revenue!C1:D5" }, book);
  expect(svg).toContain("36,000");
  expect(svg).toContain("Profit");
});
it("distinguishes an explicit blank from a zero in assertions", () => {
  const v = verify({
    sheets: [{ name: "S", cells: { A1: null } }],
    assertions: [
      { label: "blank", cell: "S!A1", equals: null },
      { label: "zero", cell: "S!A1", equals: 0 },
    ],
  });
  expect(v.verification.assertions.map((a) => a.passed)).toEqual([true, false]);
});
it("verifies long dependency chains without recursive graph traversal", () => {
  const cells: Record<string, string | number> = {};
  for (let i = 1; i < 3000; i++) cells["A" + i] = "=A" + (i + 1) + "+1";
  cells.A3000 = 1;
  expect(verify({ sheets: [{ name: "S", cells }] }).values["S!A1"]).toBe(3000);
});
