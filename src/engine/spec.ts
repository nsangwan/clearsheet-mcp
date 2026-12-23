import { z } from "zod";
const str = z
  .string()
  .max(32767)
  .regex(
    /^[^\u0000-\u0008\u000b\u000c\u000e-\u001f\ufffe\uffff\ud800-\udfff]*$/u,
  );
const scalar = z
  .union([str, z.number(), z.boolean(), z.null()])
  .describe("Text, number, boolean or blank");
const formula = str
  .min(1)
  .max(8192)
  .describe("Excel expression, leading = optional");
const cell = z
  .union([
    scalar,
    z
      .strictObject({
        value: scalar
          .optional()
          .describe("Literal, including text beginning with ="),
        formula: formula
          .optional()
          .describe("Formula used to calculate the cell value"),
        format: z
          .enum(["currency", "eur", "gbp", "aud", "percent", "date", "number"])
          .optional()
          .describe("Excel display format"),
        bold: z.boolean().optional().describe("Apply bold type"),
      })
      .refine(
        (c) => (c.value !== undefined) !== (c.formula !== undefined),
        "Cell object must set either 'value' or 'formula', not both",
      ),
  ])
  .describe("Literal, =formula string, or formatted cell");
const sheet = z
  .strictObject({
    name: str
      .min(1)
      .max(31)
      .regex(/^(?!'|.*'$)[^!\\/*?:[\]]+$/)
      .describe("Unique Excel worksheet name"),
    rows: z
      .array(z.array(cell).max(16384).describe("Cells from column A"))
      .max(10000)
      .optional()
      .describe("Rows starting at A1"),
    cells: z
      .record(z.string().regex(/^[a-zA-Z]{1,3}[1-9]\d{0,6}$/), cell)
      .optional()
      .describe("Sparse A1 address to cell mapping"),
    columnWidths: z
      .array(
        z.number().positive().max(255).describe("Column width in characters"),
      )
      .max(16384)
      .optional()
      .describe("Widths in characters from column A"),
    header: z.boolean().optional().describe("Style the first row as headers"),
    autoFilter: z
      .boolean()
      .optional()
      .describe("Enable filter across the populated rectangle"),
  })
  .refine(
    (s) =>
      s.rows?.some((row) => row.length) ||
      Object.keys(s.cells ?? {}).length > 0,
    "Sheet must include 'rows' (2D array) or 'cells' (A1 address map) with at least one cell",
  )
  .describe("Worksheet with rows or sparse cells");
const label = str.max(80);
export const chart = z
  .strictObject({
    type: z
      .enum(["bar", "line", "stacked_bar", "kpi_cards"])
      .describe("Chart geometry"),
    title: label.optional().describe("Chart heading"),
    subtitle: label.optional().describe("Supporting caption"),
    range: str
      .optional()
      .describe("Sheet!A1:C5 including header row and category column"),
    labels: z
      .array(
        label.max(32).describe("Category on the horizontal axis or KPI card"),
      )
      .min(1)
      .max(40)
      .optional()
      .describe("Category names for explicit series"),
    series: z
      .array(
        z
          .strictObject({
            name: label.max(32).describe("Legend label"),
            values: z
              .array(
                z
                  .number()
                  .describe("Numeric observation for the matching label"),
              )
              .min(1)
              .max(40)
              .describe("One value per category"),
          })
          .describe("Named numeric series"),
      )
      .min(1)
      .max(6)
      .optional()
      .describe("Chart data supplied directly"),
  })
  .describe("Chart from a worksheet rectangle or explicit labels and series");
const labelField = label.min(1).describe("Check name");
export const workbook = z.strictObject({
  sheets: z.array(sheet).min(1).max(32).describe("Ordered worksheets"),
  asOf: z.iso
    .date()
    .optional()
    .describe("UTC day for TODAY, defaults to current UTC day"),
  charts: z
    .array(chart)
    .max(8)
    .optional()
    .describe("Charts rendered after verification"),
  report: z.boolean().optional().describe("Include printable executive HTML"),
  assertions: z
    .array(
      z
        .union([
          z.strictObject({ label: labelField, formula }),
          z.strictObject({
            label: labelField,
            cell: str.describe("Sheet!A1 address"),
            equals: scalar,
            tolerance: z
              .number()
              .nonnegative()
              .optional()
              .describe("Absolute numeric tolerance"),
          }),
        ])
        .describe("Boolean expression or expected cell value"),
    )
    .max(100)
    .optional()
    .describe("All checks must pass before billing"),
});
export type Spec = z.infer<typeof workbook>;
export type Chart = z.infer<typeof chart>;
export type Value = z.infer<typeof scalar>;
export type Cell = Exclude<z.infer<typeof cell>, Value>;
export class InputError extends Error {}
export function check(
  condition: unknown,
  message = "Invalid workbook or limit exceeded",
): asserts condition {
  if (!condition) throw new InputError(message);
}
