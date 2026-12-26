import { zipSync, strToU8 } from "fflate";
import { escapeXml } from "../engine/xlsxWriter";
import { colIndexToLetter } from "./formulaTokenizer";
import type { ReportCell } from "./types";

export type AuditReportSheet = {
  name: string;
  columnWidths?: number[];
  headerRow?: boolean;
  rows: ReportCell[][];
};

const NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

const excelEscape = (s: unknown) =>
  escapeXml(
    String(s).replace(/_x[0-9a-f]{4}_/gi, (m) => "_x005F_" + m.slice(1)),
  );

const FORMAT_INDEX: Record<string, number> = {
  general: 0,
  currency: 1,
  percent: 2,
  number: 3,
  date: 4,
};

// 5 base formats * 3 weights (0=normal, 1=bold, 2=header fill+bold) = 15 cellXfs
const STYLES_XML =
  `<styleSheet xmlns="${NS}">` +
  `<numFmts count="1"><numFmt numFmtId="164" formatCode="&quot;$&quot;#,##0.00"/></numFmts>` +
  `<fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><name val="Calibri"/></font></fonts>` +
  `<fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FF0E2033"/><bgColor indexed="64"/></patternFill></fill></fills>` +
  `<borders count="1"><border/></borders>` +
  `<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>` +
  `<cellXfs count="15">` +
  [0, 1, 2]
    .flatMap((weight) =>
      [0, 164, 10, 4, 14].map(
        (numFmtId) =>
          `<xf numFmtId="${numFmtId}" fontId="${weight > 0 ? 1 : 0}" fillId="${weight === 2 ? 2 : 0}" borderId="0" xfId="0" applyFont="1" applyFill="1" applyNumberFormat="1"/>`,
      ),
    )
    .join("") +
  `</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>`;

function sanitizeSheetName(name: string, used: Set<string>): string {
  const base =
    name
      .replace(/[!\\/*?:[\]]/g, "_")
      .replace(/^'+|'+$/g, "")
      .slice(0, 31) || "Sheet";
  let candidate = base;
  let n = 2;
  while (used.has(candidate.toUpperCase())) {
    const suffix = `_${n++}`;
    candidate = base.slice(0, 31 - suffix.length) + suffix;
  }
  used.add(candidate.toUpperCase());
  return candidate;
}

/**
 * Dedicated audit report OOXML .xlsx writer:
 * - Uses fflate.zipSync DEFLATE compression (handles large audit workbooks well within limits)
 * - Strictly enforces ReportCell executable-content boundary:
 *   - { kind: "literal" } ALWAYS writes inlineStr / numeric / boolean, NEVER <f>
 *   - { kind: "report_formula" } writes trusted <f> with precomputed cached <v>
 * - Emits <calcPr calcId="191029" calcMode="auto" fullCalcOnLoad="1"/>
 */
export function writeAuditReportXlsx(
  sheets: AuditReportSheet[],
  options?: { hiddenSheets?: Set<string> },
): Uint8Array {
  const files: Record<string, Uint8Array> = {
    "_rels/.rels": strToU8(
      `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
    ),
    "xl/styles.xml": strToU8(STYLES_XML),
  };

  const usedNames = new Set<string>();
  let overrides =
    `<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>` +
    `<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>`;
  let sheetsXml = "";
  let relsXml = "";

  sheets.forEach((sheet, idx) => {
    const id = idx + 1;
    const safeName = sanitizeSheetName(sheet.name, usedNames);
    const wsPath = `worksheets/sheet${id}.xml`;
    overrides += `<Override PartName="/xl/${wsPath}" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`;
    relsXml += `<Relationship Id="rId${id}" Type="${REL}/worksheet" Target="${wsPath}"/>`;
    const hiddenAttr = options?.hiddenSheets?.has(sheet.name)
      ? ' state="hidden"'
      : "";
    sheetsXml += `<sheet name="${excelEscape(safeName)}" sheetId="${id}"${hiddenAttr} r:id="rId${id}"/>`;

    const colsXml = sheet.columnWidths?.length
      ? `<cols>${sheet.columnWidths
          .map(
            (w, cIdx) =>
              `<col min="${cIdx + 1}" max="${cIdx + 1}" width="${w}" customWidth="1"/>`,
          )
          .join("")}</cols>`
      : "";

    const rowsXml = sheet.rows
      .map((row, rIdx) => {
        const y = rIdx + 1;
        const cellsXml = row
          .map((cell, cIdx) => {
            const addr = `${colIndexToLetter(cIdx + 1)}${y}`;
            const fmtIdx = cell.format ? (FORMAT_INDEX[cell.format] ?? 0) : 0;
            const weight = sheet.headerRow && y === 1 ? 2 : cell.bold ? 1 : 0;
            const s = fmtIdx + weight * 5;

            if (cell.kind === "report_formula") {
              const fClean = cell.formula.trim().replace(/^=/, "");
              const v = cell.cachedValue;
              const t =
                typeof v === "string"
                  ? "str"
                  : typeof v === "boolean"
                    ? "b"
                    : "n";
              const vXml =
                typeof v === "boolean"
                  ? `<v>${v ? 1 : 0}</v>`
                  : `<v>${excelEscape(v)}</v>`;
              return `<c r="${addr}" s="${s}" t="${t}"><f>${escapeXml(fClean)}</f>${vXml}</c>`;
            }

            // Strictly literal — NEVER emits <f>, even if value starts with '='
            const v = cell.value;
            if (v === null || v === undefined) {
              return `<c r="${addr}" s="${s}"/>`;
            }
            if (typeof v === "string") {
              return `<c r="${addr}" s="${s}" t="inlineStr"><is><t xml:space="preserve">${excelEscape(v)}</t></is></c>`;
            }
            if (typeof v === "boolean") {
              return `<c r="${addr}" s="${s}" t="b"><v>${v ? 1 : 0}</v></c>`;
            }
            return `<c r="${addr}" s="${s}" t="n"><v>${Number.isFinite(v) ? v : 0}</v></c>`;
          })
          .join("");
        return `<row r="${y}">${cellsXml}</row>`;
      })
      .join("");

    files[`xl/${wsPath}`] = strToU8(
      `<worksheet xmlns="${NS}"><sheetFormatPr defaultColWidth="18" defaultRowHeight="15"/>${colsXml}<sheetData>${rowsXml}</sheetData></worksheet>`,
    );
  });

  files["[Content_Types].xml"] = strToU8(
    `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>${overrides}</Types>`,
  );
  files["xl/workbook.xml"] = strToU8(
    `<workbook xmlns="${NS}" xmlns:r="${REL}"><sheets>${sheetsXml}</sheets><calcPr calcId="191029" calcMode="auto" fullCalcOnLoad="1"/></workbook>`,
  );
  files["xl/_rels/workbook.xml.rels"] = strToU8(
    `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${relsXml}<Relationship Id="rId${sheets.length + 1}" Type="${REL}/styles" Target="styles.xml"/></Relationships>`,
  );

  return zipSync(files, { level: 6 });
}
