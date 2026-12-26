import { writeAuditReportXlsx } from "./auditXlsxWriter";
import type { ReportCell } from "./types";

const L = (
  value: string | number | boolean | null,
  opts?: { format?: "currency" | "percent" | "number"; bold?: boolean },
): ReportCell => ({ kind: "literal", value, ...opts });

const F = (
  formula: string,
  cachedValue: string | number | boolean,
  opts?: { format?: "currency" | "percent" | "number"; bold?: boolean },
): ReportCell => ({ kind: "report_formula", formula, cachedValue, ...opts });

/**
 * Generates an authentic 4-tab Financial Model v1 vs v2 .xlsx pair for 1-click sample audit:
 * - Tab 1: Summary (P&L with inserted row in v2, material revenue variance, immaterial $0.40 rounding noise)
 * - Tab 2: Dept_Detail (v1) -> Departments (v2, renamed tab + hardcoded override in formula row + #DIV/0! error)
 * - Tab 3: Assumptions (with external workbook link in v2)
 * - Tab 4: Staging (hidden worksheet with active formulas)
 */
export function generateSampleAuditWorkbooks(): {
  v1Name: string;
  v1Bytes: Uint8Array;
  v2Name: string;
  v2Bytes: Uint8Array;
} {
  const v1Bytes = writeAuditReportXlsx(
    [
      {
        name: "Summary",
        headerRow: true,
        columnWidths: [26, 16, 16, 16, 16],
        rows: [
          [L("Line Item", { bold: true }), L("Q1", { bold: true }), L("Q2", { bold: true }), L("Q3", { bold: true }), L("Q4", { bold: true })],
          [L("Subscription Revenue"), L(240000), L(255000), L(268000), L(290000)],
          [L("Services Revenue"), L(42000), L(45000), L(46000), L(48000)],
          [L("Total Revenue", { bold: true }), F("SUM(B2:B3)", 282000, { bold: true }), F("SUM(C2:C3)", 300000, { bold: true }), F("SUM(D2:D3)", 314000, { bold: true }), F("SUM(E2:E3)", 338000, { bold: true })],
          [L("Operating Expenses"), F("Dept_Detail!B6", 110000), F("Dept_Detail!C6", 112000), F("Dept_Detail!D6", 115000), F("Dept_Detail!E6", 118000)],
          [L("Operating Profit", { bold: true }), F("B4-B5", 172000, { bold: true }), F("C4-C5", 188000, { bold: true }), F("D4-D5", 199000, { bold: true }), F("E4-E5", 220000, { bold: true })],
        ],
      },
      {
        name: "Dept_Detail",
        headerRow: true,
        columnWidths: [22, 14, 14, 14, 14],
        rows: [
          [L("Department", { bold: true }), L("Q1", { bold: true }), L("Q2", { bold: true }), L("Q3", { bold: true }), L("Q4", { bold: true })],
          [L("Engineering"), L(48000), L(49000), L(50000), L(51000)],
          [L("Sales"), L(28000), L(28500), L(29000), L(29500)],
          [L("Marketing"), L(18000), L(18500), L(19500), L(20500)],
          [L("Operations"), L(16000), L(16000), L(16500), L(17000)],
          [L("Total Opex", { bold: true }), F("SUM(B2:B5)", 110000, { bold: true }), F("SUM(C2:C5)", 112000, { bold: true }), F("SUM(D2:D5)", 115000, { bold: true }), F("SUM(E2:E5)", 118000, { bold: true })],
        ],
      },
      {
        name: "Assumptions",
        headerRow: true,
        columnWidths: [26, 16],
        rows: [
          [L("Driver", { bold: true }), L("Value", { bold: true })],
          [L("Target Gross Margin"), L(0.74, { format: "percent" })],
          [L("FX Buffer"), L(1250)],
        ],
      },
      {
        name: "Staging",
        headerRow: true,
        columnWidths: [22, 16],
        rows: [
          [L("Check", { bold: true }), L("Amount", { bold: true })],
          [L("Annual Revenue"), F("SUM(Summary!B4:E4)", 1234000)],
        ],
      },
    ],
    { hiddenSheets: new Set(["Staging"]) },
  );

  const v2Bytes = writeAuditReportXlsx(
    [
      {
        name: "Summary",
        headerRow: true,
        columnWidths: [26, 16, 16, 16, 16],
        rows: [
          [L("Line Item", { bold: true }), L("Q1", { bold: true }), L("Q2", { bold: true }), L("Q3", { bold: true }), L("Q4", { bold: true })],
          [L("Subscription Revenue"), L(240000), L(255000.4), L(268000), L(318500)], // Q2 immaterial $0.40 noise, Q4 +$28,500 material
          [L("Usage Overage Revenue"), L(0), L(4500), L(7200), L(9800)], // Inserted row shifting coordinates!
          [L("Services Revenue"), L(42000), L(45000), L(46000), L(48000)],
          // Q4 Total Revenue overwritten with a hardcoded literal instead of =SUM(E2:E4)!
          [L("Total Revenue", { bold: true }), F("SUM(B2:B4)", 282000, { bold: true }), F("SUM(C2:C4)", 304500.4, { bold: true }), F("SUM(D2:D4)", 321200, { bold: true }), L(372000, { bold: true })],
          [L("Operating Expenses"), F("Departments!B6", 110000), F("Departments!C6", 112000), F("Departments!D6", 115000), F("Departments!E6", 131500)],
          [L("Operating Profit", { bold: true }), F("B5-B6", 172000, { bold: true }), F("C5-C6", 192500.4, { bold: true }), F("D5-D6", 206200, { bold: true }), F("E5-E6", 240500, { bold: true })],
        ],
      },
      {
        name: "Departments",
        headerRow: true,
        columnWidths: [22, 14, 14, 14, 14, 16],
        rows: [
          [L("Department", { bold: true }), L("Q1", { bold: true }), L("Q2", { bold: true }), L("Q3", { bold: true }), L("Q4", { bold: true }), L("Q4 YoY %", { bold: true })],
          [L("Engineering"), L(48000), L(49000), L(50000), L(56000), F("(E2-B2)/B2", 0.1667, { format: "percent" })],
          [L("Sales"), L(28000), L(28500), L(29000), L(31500), F("(E3-B3)/B3", 0.125, { format: "percent" })],
          [L("Marketing"), L(0), L(18500), L(19500), L(27000), F("(E4-B4)/B4", "#DIV/0!")], // #DIV/0! error!
          [L("Operations"), L(16000), L(16000), L(16500), L(17000), F("(E5-B5)/B5", 0.0625, { format: "percent" })],
          [L("Total Opex", { bold: true }), F("SUM(B2:B5)", 92000, { bold: true }), F("SUM(C2:C5)", 112000, { bold: true }), F("SUM(D2:D5)", 115000, { bold: true }), F("SUM(E2:E5)+1500", 133000, { bold: true }), L("")], // +1500 formula plug!
        ],
      },
      {
        name: "Assumptions",
        headerRow: true,
        columnWidths: [26, 16],
        rows: [
          [L("Driver", { bold: true }), L("Value", { bold: true })],
          [L("Target Gross Margin"), L(0.75, { format: "percent" })],
          [L("FX Buffer"), F("[1]PriorYear.xlsx!B4", 1250)], // External link!
        ],
      },
      {
        name: "Staging",
        headerRow: true,
        columnWidths: [22, 16],
        rows: [
          [L("Check", { bold: true }), L("Amount", { bold: true })],
          [L("Annual Revenue"), F("SUM(Summary!B5:E5)", 1279700.4)],
        ],
      },
    ],
    { hiddenSheets: new Set(["Staging"]) },
  );

  return {
    v1Name: "FY26_Operating_Model_v1.xlsx",
    v1Bytes,
    v2Name: "FY26_Operating_Model_v2.xlsx",
    v2Bytes,
  };
}
