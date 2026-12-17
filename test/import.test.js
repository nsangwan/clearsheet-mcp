import csv from "./currency.csv?raw";
import { writeXlsx } from "../src/engine/xlsxWriter";
import { XMLParser } from "fast-xml-parser";
import { unzipSync, strFromU8 } from "fflate";

import { expect, it } from "vitest";
import { summarizeImport, toWorkbook } from "../public/import.js";
import { verify } from "../src/engine/evaluator";

it("handles quoted commas, escaped quotes, line breaks, blanks and numeric CSV", () => {
  const spec = toWorkbook(
    '\ufeffItem,Price,Units\r\n"A, ""large""","12.50",2\r\n"Two\r\nlines",,-3\r\n',
  );
  expect(spec.sheets[0]).toEqual({
    name: "Data",
    header: true,
    rows: [
      ["Item", "Price", "Units"],
      ['A, "large"', 12.5, 2],
      ["Two\nlines", null, -3],
      ["Total", null, "=SUM(C2:C3)"],
    ],
  });
});

it("imports Excel tabs with embedded commas and optional totals", () => {
  const text = "Name, region\tQty\tNote\nWest\t+2\t3\nEast\t.5\ttext\n";
  const sheet = toWorkbook(text, "Sales", false).sheets[0];
  expect(sheet.name).toBe("Sales");
  expect(sheet.rows).toEqual([
    ["Name, region", "Qty", "Note"],
    ["West", 2, 3],
    ["East", 0.5, "text"],
  ]);
  expect(toWorkbook(text).sheets[0].rows.at(-1)).toEqual([
    "Total",
    "=SUM(B2:B3)",
    null,
  ]);
});

it("totals the first column and columns past Z", () => {
  const spec = toWorkbook(
    ["Head", "1"].map((x) => Array(27).fill(x).join(",")).join("\n"),
  );
  expect(spec.sheets[0].rows[2][0]).toBe("=SUM(A2:A2)");
  expect(spec.sheets[0].rows[2][26]).toBe("=SUM(AA2:AA2)");
});

it("keeps spreadsheet expressions literal even with totals enabled", () => {
  const expressions = ["=1+2", "+A1", "-B2", "@SUM(A1)", "  =1/0"];
  const spec = toWorkbook(
    "Text,Amount\n" + expressions.map((x) => x + ",-2").join("\n"),
  );
  expect(spec.sheets[0].rows.slice(1, -1)).toEqual(
    expressions.map((value) => [{ value }, -2]),
  );
  const { verification, values } = verify(spec);
  expect(verification).toMatchObject({ formulaCount: 1, errors: [] });
  expect(values["Data!A2"]).toBe("=1+2");
  expect(values["Data!B7"]).toBe(-10);
});

it.each(["", " \t\r\n", 'a,b\n"unfinished'])(
  "rejects invalid input %j",
  (text) => {
    expect(() => toWorkbook(text)).toThrow();
  },
);

it.each([",", "\t"])(
  "preserves integer identifiers with delimiter %j",
  (sep) => {
    const ids = [
      "0012",
      "07030",
      "000",
      "+001",
      "-003",
      "1234567890123456",
      "98765432109876543210",
    ];
    const text =
      ["Identifier", "Value"].join(sep) +
      "\n" +
      ids.map((id, i) => id + sep + (i ? "0.5" : "0")).join("\n");
    for (const totals of [true, false]) {
      const { spec, summedColumns } = summarizeImport(text, "Data", totals);
      expect(spec.sheets[0].rows.slice(1, ids.length + 1)).toEqual(
        ids.map((id, i) => [id, i ? 0.5 : 0]),
      );
      expect(summedColumns).toEqual(totals ? ["Value"] : []);
    }
  },
);

it("only sums additive numeric columns and reports the same headers", () => {
  const excluded = [
    "Invoice ID",
    "SKU",
    "ZIP",
    "Account Code",
    "Phone",
    "Year",
    "order_id",
    "Order #",
    "Ref",
    "Postal Code",
    "acct",
    "pct",
    "Percent",
    "Rate",
    "Ratio",
    "Unit Price",
    "unit_price",
    "Tracking",
    "CustomerID",
    "Margin %",
  ];
  const included = [
    "Amount",
    "Revenue",
    "Qty",
    "Cost",
    "Units",
    "Hours",
    "Subtotal",
    "Tax",
    "Fee",
    "Invoice Amount",
    "Order Total",
    "Paid",
  ];
  const headers = [...excluded, ...included];
  const { spec, summedColumns } = summarizeImport(
    headers.join(",") + "\n" + headers.map(() => 42).join(","),
  );
  expect(summedColumns).toEqual(included);
  const total = spec.sheets[0].rows[2];
  expect(total.slice(0, excluded.length)).toEqual([
    "Total",
    ...excluded.slice(1).map(() => null),
  ]);
  expect(total.slice(excluded.length)).toEqual(
    included.map(() => expect.stringMatching(/^=SUM\(/)),
  );
  expect(toWorkbook("ID,SKU\n123,456").sheets[0].rows).toHaveLength(2);
});

it("exports #104 with four verified numeric totals and matching Excel styles", () => {
  const { spec, summedColumns } = summarizeImport(csv);
  expect(summedColumns).toEqual(["USD", "Comma", "EUR", "Plain"]);
  const book = verify(spec);
  expect(book.verification).toMatchObject({ formulaCount: 4, errors: [] });
  const files = unzipSync(writeXlsx(book));
  const parse = (path) =>
    new XMLParser({ ignoreAttributes: false }).parse(strFromU8(files[path]));
  const styles = parse("xl/styles.xml").styleSheet;
  const sheet = parse("xl/worksheets/sheet1.xml").worksheet;
  const formats = Object.fromEntries(
    styles.numFmts.numFmt.map((f) => [f["@_numFmtId"], f["@_formatCode"]]),
  );
  expect(formats).toEqual({
    164: '"$"#,##0.00',
    165: '"€"#,##0.00',
    166: '"£"#,##0.00',
    167: '"A$"#,##0.00',
  });
  const expected = [
    [1250.5, 1250.5, 95, 100],
    [450, 450, 10.5, 50],
    [1700.5, 1700.5, 105.5, 150],
  ];
  for (const [i, row] of expected.entries()) {
    for (const [j, n] of row.entries()) {
      const col = "BCDE"[j];
      const cell = sheet.sheetData.row[i + 1].c[j + 1];
      expect(cell).toMatchObject({ "@_r": col + (i + 2), "@_t": "n", v: n });
      expect(styles.cellXfs.xf[cell["@_s"] ?? 0]["@_numFmtId"]).toBe(
        ["164", "4", "165", "0"][j],
      );
      if (i === 2) expect(cell.f).toBe(`SUM(${col}2:${col}3)`);
    }
  }
});

it.each([
  ["-$450.00", -450, "currency"],
  ["($450.00)", -450, "currency"],
  ["£95.00", 95, "gbp"],
  ["A$1,200.00", 1200, "aud"],
  ["€1.250,50", 1250.5, "eur"],
  ["-€10,50", -10.5, "eur"],
  ["1.250,50", 1250.5, "number"],
  ["1,250", 1250, "number"],
  ["12.5%", 0.125, "percent"],
  ["(4.2%)", -0.042, "percent"],
])("imports %s and respects percentage semantics", (input, value, format) => {
  const { spec, summedColumns } = summarizeImport("Item\tPrice\nA\t" + input);
  const rows = spec.sheets[0].rows;
  expect(rows[1][1]).toEqual({ value, format });
  if (format === "percent") {
    expect(summedColumns).toEqual([]);
    expect(rows).toHaveLength(2);
  } else {
    expect(rows[2][1]).toEqual({ formula: "=SUM(B2:B2)", format });
    expect(verify(spec).values["Data!B3"]).toBe(value);
  }
});

it("preserves dates, codes and invalid grouping", () => {
  const texts = [
    "00123",
    "2026-12-17",
    "12/04/2026",
    "SKU-12",
    "1,23,456",
    "$12,34.56",
    "1.2.3",
  ];
  expect(
    toWorkbook(
      "ID\tValue\n" + texts.map((t) => "A\t" + t).join("\n"),
    ).sheets[0].rows.slice(1),
  ).toEqual(texts.map((t) => ["A", t]));
});
