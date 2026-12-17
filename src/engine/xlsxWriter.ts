import { type Verified, position, col } from "./evaluator";
import { check } from "./spec";
const encoder = new TextEncoder();
const crcTable = Uint32Array.from({ length: 256 }, (_, n) => {
  for (let i = 0; i < 8; i++) n = (n >>> 1) ^ (n & 1 ? 0xedb88320 : 0);
  return n;
});
function zip(files: Record<string, string>) {
  const entries = Object.entries(files).map(([path, xml]) => ({
    name: encoder.encode(path),
    data: encoder.encode(xml),
    offset: 0,
    crc: 0,
  }));
  const size = entries.reduce(
    (n, e) => n + 76 + 2 * e.name.length + e.data.length,
    22,
  );
  check(size < 8000000, "Workbook exceeds 8 MB");
  const bytes = new Uint8Array(size),
    view = new DataView(bytes.buffer);
  let i = 0;
  function word(n: number) {
    view.setUint16(i, n, true);
    i += 2;
  }
  function long(n: number) {
    view.setUint32(i, n, true);
    i += 4;
  }
  function put(b: Uint8Array) {
    bytes.set(b, i);
    i += b.length;
  }
  function header(e: (typeof entries)[number]) {
    word(20);
    word(0);
    word(0);
    word(0);
    word(33);
    long(e.crc);
    long(e.data.length);
    long(e.data.length);
    word(e.name.length);
    word(0);
  }
  for (const e of entries) {
    e.offset = i;
    let crc = -1;
    for (const b of e.data) crc = (crc >>> 8) ^ crcTable[(crc ^ b) & 255];
    e.crc = ~crc;
    long(0x04034b50);
    header(e);
    put(e.name);
    put(e.data);
  }
  const start = i;
  for (const e of entries) {
    long(0x02014b50);
    word(20);
    header(e);
    word(0);
    word(0);
    word(0);
    long(0);
    long(e.offset);
    put(e.name);
  }
  const length = i - start;
  long(0x06054b50);
  word(0);
  word(0);
  word(entries.length);
  word(entries.length);
  long(length);
  long(start);
  word(0);
  return bytes;
}
export const escapeXml = (s: unknown) =>
  String(s)
    .replaceAll("&", "&amp;")
    .replaceAll("<", "&lt;")
    .replaceAll(">", "&gt;")
    .replaceAll('"', "&quot;")
    .replaceAll("\r", "&#13;");
const excel = (s: unknown) =>
  escapeXml(
    String(s).replace(/_x[0-9a-f]{4}_/gi, (m) => "_x005F_" + m.slice(1)),
  );
const ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
  rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const relationships = (body: string) =>
  '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
  body +
  "</Relationships>";
const link = (i: number, type: string, target: string) =>
  '<Relationship Id="rId' +
  i +
  '" Type="' +
  rel +
  "/" +
  type +
  '" Target="' +
  target +
  '"/>';
const override = (path: string, type: string) =>
  '<Override PartName="/xl/' +
  path +
  '.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.' +
  type +
  '+xml"/>';
const currencySymbols = ["$", "€", "£", "A$"];
const customFormats = currencySymbols
  .map(
    (symbol, i) =>
      `<numFmt numFmtId="${164 + i}" formatCode="&quot;${symbol}&quot;#,##0.00"/>`,
  )
  .join("");
const formatIds = {
  currency: 164,
  percent: 10,
  date: 14,
  number: 4,
  eur: 165,
  gbp: 166,
  aud: 167,
};
const formats = [0, ...Object.values(formatIds)];
const styles =
  '<styleSheet xmlns="' +
  ns +
  '"><numFmts count="' +
  currencySymbols.length +
  '">' +
  customFormats +
  '</numFmts><fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><name val="Calibri"/></font></fonts><fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FFFFD400"/><bgColor indexed="64"/></patternFill></fill></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="' +
  formats.length * 3 +
  '">' +
  [0, 1, 2]
    .flatMap((k) =>
      formats.map(
        (f) =>
          '<xf numFmtId="' +
          f +
          '" fontId="' +
          Number(k > 0) +
          '" fillId="' +
          (k === 2 ? 2 : 0) +
          '" borderId="0" xfId="0" applyFont="1" applyFill="1" applyNumberFormat="1"/>',
      ),
    )
    .join("") +
  '</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>';
export function writeXlsx(book: Verified) {
  check(book.verification.zeroErrorProof);
  const files: Record<string, string> = {
    "_rels/.rels": relationships(link(1, "officeDocument", "xl/workbook.xml")),
    "xl/styles.xml": styles,
  };
  let types = override("workbook", "sheet.main") + override("styles", "styles"),
    sheets = "",
    links = "";
  book.spec.sheets.forEach((sheet, index) => {
    const id = index + 1,
      path = "worksheets/sheet" + id;
    types += override(path, "worksheet");
    links += link(id, "worksheet", path + ".xml");
    sheets +=
      '<sheet name="' +
      excel(sheet.name) +
      '" sheetId="' +
      id +
      '" r:id="rId' +
      id +
      '"/>';
    const rows = new Map<number, string[]>();
    let max = 1,
      last = 1;
    const entries = [...book.cells]
      .filter(([k]) => k.startsWith(sheet.name + "!"))
      .map(([key, c]) => {
        const addr = key.split("!")[1];
        return { addr, key, c, ...position(addr) };
      })
      .sort((a, b) => a.y - b.y || a.x - b.x);
    for (const { addr, c, key, x, y } of entries) {
      const v = book.values[key],
        f = c.formula !== undefined;
      const style =
        (c.format ? formats.indexOf(formatIds[c.format]) : 0) +
        formats.length * (sheet.header && y === 1 ? 2 : c.bold ? 1 : 0);
      const type =
        typeof v === "string"
          ? f
            ? "str"
            : "inlineStr"
          : typeof v === "boolean"
            ? "b"
            : "n";
      const formula = f
        ? "<f>" +
          escapeXml(
            c
              .formula!.trim()
              .replace(/^=/, "")
              .replace(
                /"(?:[^"]|"")*"|'(?:[^']|'')*'|\bCONCAT(?=\s*\()/gi,
                (token) =>
                  token.toUpperCase() === "CONCAT" ? "_xlfn.CONCAT" : token,
              ),
          ) +
          "</f>"
        : "";
      const value =
        v === null
          ? ""
          : type === "inlineStr"
            ? '<is><t xml:space="preserve">' + excel(v) + "</t></is>"
            : "<v>" + (typeof v === "boolean" ? +v : excel(v)) + "</v>";
      if (!rows.has(y)) rows.set(y, []);
      rows
        .get(y)!
        .push(
          '<c r="' +
            addr +
            '" s="' +
            style +
            '" t="' +
            type +
            '">' +
            formula +
            value +
            "</c>",
        );
      max = Math.max(max, x);
      last = y;
    }
    const columns = sheet.columnWidths
      ?.map(
        (w, i) =>
          '<col min="' +
          (i + 1) +
          '" max="' +
          (i + 1) +
          '" width="' +
          w +
          '" customWidth="1"/>',
      )
      .join("");
    const data = [...rows]
      .map(([y, row]) => '<row r="' + y + '">' + row.join("") + "</row>")
      .join("");
    const filter = sheet.autoFilter
      ? '<autoFilter ref="A1:' + col(max) + last + '"/>'
      : "";
    files["xl/" + path + ".xml"] =
      '<worksheet xmlns="' +
      ns +
      '"><sheetFormatPr defaultColWidth="16" defaultRowHeight="15"/>' +
      (columns ? "<cols>" + columns + "</cols>" : "") +
      "<sheetData>" +
      data +
      "</sheetData>" +
      filter +
      "</worksheet>";
  });
  files["[Content_Types].xml"] =
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>' +
    types +
    "</Types>";
  files["xl/workbook.xml"] =
    '<workbook xmlns="' +
    ns +
    '" xmlns:r="' +
    rel +
    '"><sheets>' +
    sheets +
    '</sheets><calcPr calcId="191029" fullCalcOnLoad="0"/></workbook>';
  files["xl/_rels/workbook.xml.rels"] = relationships(
    links + link(book.spec.sheets.length + 1, "styles", "styles.xml"),
  );
  return zip(files);
}
export async function hash(input: string | Uint8Array<ArrayBuffer>) {
  const digest = await crypto.subtle.digest(
    "SHA-256",
    typeof input === "string" ? encoder.encode(input) : input,
  );
  return Array.from(new Uint8Array(digest), (v) =>
    v.toString(16).padStart(2, "0"),
  ).join("");
}
