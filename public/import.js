// Tabs outside quoted fields distinguish spreadsheet pastes from comma CSV.
function delimiter(text) {
  let quoted = false;
  for (const char of text) {
    if (char === '"') quoted = !quoted;
    if (quoted) continue;
    if (char === "\t") return "\t";
    if (char === "\n" || char === "\r") break;
  }
  return ",";
}

const currencies = { $: "currency", "€": "eur", "£": "gbp", A$: "aud" };

function formattedNumber(text) {
  const accounting = text.startsWith("(") && text.endsWith(")");
  const match = /^([+-]?)(A\$|[$€£])?\s*([\d.,]+)(%?)$/.exec(
    accounting ? text.slice(1, -1).trim() : text,
  );
  if (!match) return;
  const [, sign, symbol, digits, percent] = match;
  if ((accounting && sign) || (symbol && percent) || /^0\d/.test(digits))
    return;

  // Validate grouping before removing separators. A lone dot stays decimal.
  let decimal;
  if (/^[1-9]\d{0,2}(?:,\d{3})+(?:\.\d+)?$/.test(digits))
    decimal = digits.replaceAll(",", "");
  else if (/^(?:\d+|[1-9]\d{0,2}(?:\.\d{3})+),\d+$/.test(digits))
    decimal = digits.replaceAll(".", "").replace(",", ".");
  else if (/^(?:\d+(?:\.\d+)?|\.\d+)$/.test(digits)) decimal = digits;
  else return;
  if (/^\d{16}/.test(decimal)) return;
  const amount = Number(decimal + (percent ? "e-2" : ""));
  if (!Number.isFinite(amount)) return;
  return {
    value: accounting || sign === "-" ? -amount : amount,
    format: percent ? "percent" : (currencies[symbol] ?? "number"),
  };
}

function literal(text, header) {
  if (
    text.length > 32767 ||
    /[\x00-\x08\x0b\x0c\x0e-\x1f\ufffe\uffff\ud800-\udfff]/u.test(text)
  )
    throw new Error(
      "A cell contains invalid characters or exceeds 32,767 characters.",
    );
  const trimmed = text.trim();
  // Keep padding and digits that Excel or Number could silently discard.
  if (/^[+-]?(?:0\d+|\d{16,})$/.test(trimmed)) return text;
  if (
    /^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:e[+-]?\d+)?$/i.test(trimmed) &&
    Number.isFinite(Number(trimmed))
  )
    return Number(trimmed);
  const formatted = !header && formattedNumber(trimmed);
  if (formatted) return formatted;
  // ClearSheet interprets bare strings starting with "=" as formulas.
  return /^[=+@-]/.test(trimmed) ? { value: text } : text || null;
}

function column(index) {
  let name = "";
  for (let n = index + 1; n; n = Math.floor((n - 1) / 26))
    name = String.fromCharCode(65 + ((n - 1) % 26)) + name;
  return name;
}

function summable(header) {
  const tokens = header
    .replace(/([a-z])([A-Z])/g, "$1 $2")
    .toLowerCase()
    .split(/[^a-z0-9]+/);
  if (
    tokens.some((token) =>
      /^(id|sku|zip|postal|postcode|zipcode|code|phone|tel|mobile|ref|reference|tracking|year|month|day|rate|pct|percent|margin|ratio|price)$/.test(
        token,
      ),
    ) ||
    header.includes("%")
  )
    return false;
  // Invoice and order numbers are identifiers, but invoice amounts are additive.
  return (
    !tokens.some((token) => /^(invoice|inv|account|acct|order)$/.test(token)) ||
    tokens.some((token) =>
      /^(amounts?|qty|quantity|revenue|costs?|totals?|subtotal|tax|fees?|hours?|units?)$/.test(
        token,
      ),
    )
  );
}

export function toWorkbook(text, name, totals) {
  return summarizeImport(text, name, totals).spec;
}

export function summarizeImport(text, name = "Data", totals = true) {
  name = name.trim() || "Data";
  if (
    name.length > 31 ||
    /^'|'$|[!\\/*?:[\]\x00-\x1f\ufffe\uffff\ud800-\udfff]/u.test(name)
  )
    throw new Error("Enter a valid Excel sheet name of up to 31 characters.");
  text = text
    .replace(/^\ufeff/, "")
    .replace(/\r\n?/g, "\n")
    .replace(/(?<!\n)\n+$/, "");
  if (!text.trim()) throw new Error("Paste data or choose a CSV or TSV file.");
  if (text.length > 512000)
    throw new Error("Import a smaller selection (512 KB maximum).");
  const separator = delimiter(text);
  const rows = [],
    numeric = [],
    formats = [];
  let row = [],
    field = "",
    quoted = false,
    cells = 0;
  for (let i = 0; i <= text.length; i++) {
    const char = text[i];
    if (quoted) {
      if (char === undefined) throw new Error("Missing closing quote.");
      if (char !== '"') field += char;
      else if (text[i + 1] === '"') {
        field += '"';
        i++;
      } else quoted = false;
    } else if (char === '"' && !field) {
      quoted = true;
    } else if (char === separator || char === "\n" || char === undefined) {
      if (++cells > 10000) throw new Error("Import up to 10,000 cells.");
      const value = literal(field, rows.length === 0);
      const index = row.length;
      if (rows.length && value !== null && numeric[index] !== false) {
        const format = value?.format;
        numeric[index] =
          typeof (value?.value ?? value) === "number" && format !== "percent";
        if (format)
          formats[index] =
            formats[index] && formats[index] !== format ? "number" : format;
      }
      row.push(value);
      field = "";
      if (char !== separator) {
        rows.push(row);
        row = [];
      }
    } else field += char;
  }
  // Apply the inferred display format to plain amounts in formatted columns.
  for (const row of rows.slice(1))
    row.forEach((value, index) => {
      if (typeof value === "number" && numeric[index] && formats[index])
        row[index] = { value, format: formats[index] };
    });
  const summedColumns = [];
  if (totals) {
    numeric.forEach((isNumber, index) => {
      if (!isNumber) return;
      const cell = rows[0][index];
      const header = String(cell?.value ?? cell ?? "").trim();
      if (formats[index] || summable(header))
        summedColumns.push(header || column(index));
      else numeric[index] = false;
    });
  }
  if (summedColumns.length) {
    const total = Array.from(numeric, (isNumber, index) => {
      if (!isNumber) return index === 0 ? "Total" : null;
      const col = column(index);
      const formula = `=SUM(${col}2:${col}${rows.length})`;
      const format = formats[index];
      return format ? { formula, format } : formula;
    });
    if (cells + total.length > 10000)
      throw new Error(
        "The totals row would exceed 10,000 cells. Disable totals or import fewer rows.",
      );
    rows.push(total);
  }
  const spec = { sheets: [{ name, header: true, rows }] };
  if (new TextEncoder().encode(JSON.stringify(spec)).length > 512000)
    throw new Error("The workbook exceeds 512 KB. Import fewer rows.");
  return { spec, summedColumns };
}
