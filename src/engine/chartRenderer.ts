import { chart, check, type Chart } from "./spec";
import type { Verified } from "./evaluator";
import { escapeXml as esc } from "./xlsxWriter";
const colors = [
  "#ffd400",
  "#202630",
  "#25866e",
  "#dd6534",
  "#596ada",
  "#ac4677",
];
function data(c: Chart, book?: Verified) {
  if (c.range) {
    check(
      book && !c.labels && !c.series,
      "Supply worksheets and a range, or explicit data",
    );
    const { data, width } = book.range(c.range);
    check(
      width >= 2 && width <= 7 && data.length / width <= 41,
      "Invalid chart dimensions",
    );
    const labels = data
      .filter((_, i) => i >= width && i % width === 0)
      .map(String);
    const series = data.slice(1, width).map((name, j) => ({
      name: String(name),
      values: data.filter((_, i) => i >= width && i % width === j + 1),
    }));
    c = chart.parse({ type: c.type, labels, series });
  }
  const { labels, series } = c;
  check(
    labels &&
      series &&
      series.every(
        (s) =>
          s.values.length === labels.length &&
          s.values.every((v) => Math.abs(v) <= 1e15),
      ),
    "Provide a numeric value per category",
  );
  return { labels, series };
}
const fmt = (v: number) => {
  const magnitude = Math.abs(v);
  if (magnitude >= 1e10 || (magnitude > 0 && magnitude < 0.00001))
    return v.toExponential(4);
  return v.toLocaleString("en-US", { maximumSignificantDigits: 12 });
};
export function render(c: Chart, book?: Verified) {
  const { labels, series } = data(c, book);
  const cards = c.type === "kpi_cards",
    stack = c.type === "stacked_bar";
  const step = Math.max(
    110,
    stack ? 100 : series.length * 70,
    ...labels.map((x) => x.length * 8 + 20),
  );
  const width = cards
    ? 900
    : Math.max(800, labels.length * step + 130, series.length * 260 + 60);
  const height = cards
    ? 110 + Math.ceil((labels.length * series.length) / 3) * 125
    : 490;
  let body = "";
  function text(
    x: number,
    y: number,
    v: string,
    size = 14,
    anchor = "start",
    bold = false,
    color = "#111318",
  ) {
    body +=
      '<text x="' +
      x +
      '" y="' +
      y +
      '" font-size="' +
      size +
      '" text-anchor="' +
      anchor +
      '" font-weight="' +
      (bold ? 700 : 400) +
      '" fill="' +
      color +
      '">' +
      esc(v) +
      "</text>";
  }
  function rect(x: number, y: number, w: number, h: number, color: string) {
    body +=
      '<rect x="' +
      x +
      '" y="' +
      y +
      '" width="' +
      w +
      '" height="' +
      h +
      '" rx="3" fill="' +
      color +
      '"/>';
  }
  rect(0, 0, width, height, "#fff");
  text(
    32,
    40,
    c.title ?? "Overview",
    Math.min(24, (width - 64) / Math.max(1, (c.title?.length ?? 0) * 0.7)),
    "start",
    true,
  );
  text(32, 66, c.subtitle ?? "", 15, "start", false, "#63666b");
  if (cards) {
    let i = 0;
    for (const [j, s] of series.entries())
      s.values.forEach((v, k) => {
        const x = 26 + (i % 3) * 286,
          y = 88 + Math.floor(i++ / 3) * 125;
        rect(x, y, 274, 114, "#f7f6f0");
        rect(x, y, 5, 114, colors[j]);
        text(x + 17, y + 23, s.name, 12);
        text(x + 17, y + 46, labels[k]);
        text(x + 17, y + 90, fmt(v), 26, "start", true);
      });
  } else {
    const positive = labels.map(() => 0),
      negative = [...positive];
    const all = series.flatMap((s) => s.values);
    const totals = (sign: number) =>
      labels.map(
        (_, i) =>
          series.reduce((sum, s) => sum + Math.max(0, s.values[i] * sign), 0) *
          sign,
      );
    const low = Math.min(0, ...(stack ? totals(-1) : all)),
      high = Math.max(0, ...(stack ? totals(1) : all));
    const scale = Math.pow(
      10,
      Math.floor(Math.log10(Math.max(1e-10, high - low) / 5)),
    );
    const interval =
      Math.max(1, Math.ceil((high - low || 1) / 5 / scale)) * scale;
    const tick = all.every(Number.isInteger) ? Math.ceil(interval) : interval;
    const min = Math.floor(low / tick) * tick,
      max = Math.ceil(high / tick) * tick || (!low ? tick : 0);
    const y = (v: number) => 420 - (270 * (v - min)) / (max - min);
    for (let i = Math.round(min / tick); i <= Math.round(max / tick); i++) {
      const v = i * tick;
      rect(98, y(v), width - 130, 1, i ? "#e6e5df" : "#999");
      text(88, y(v) + 5, fmt(v), 13, "end");
    }
    const space = (width - 130) / labels.length,
      center = (i: number) => 98 + space * (i + 0.5);
    labels.forEach((l, i) => text(center(i), 459, l, 14, "middle"));
    series.forEach((s, j) => {
      const x = 32 + j * 260;
      rect(x, 93, 12, 12, colors[j]);
      text(x + 20, 104, s.name);
      if (c.type === "line")
        body +=
          '<polyline points="' +
          s.values.map((v, i) => center(i) + "," + y(v)).join(" ") +
          '" stroke="' +
          colors[j] +
          '" stroke-width="4" fill="none"/>';
      s.values.forEach((v, i) => {
        const w = stack
          ? Math.min(92, space * 0.65)
          : Math.min(90, (space * 0.76) / series.length);
        const cx =
          center(i) +
          (stack || c.type === "line" ? 0 : (j - (series.length - 1) / 2) * w);
        const base = v < 0 ? negative : positive,
          start = stack ? base[i] : 0;
        base[i] += v;
        const end = y(start + v),
          h = Math.abs(end - y(start));
        if (c.type === "line")
          body +=
            '<circle cx="' +
            cx +
            '" cy="' +
            end +
            '" r="6" fill="' +
            colors[j] +
            '" stroke="#111318"/>';
        else rect(cx - w / 2 + 1, Math.min(end, y(start)), w - 2, h, colors[j]);
        const inside = stack && h > 20;
        text(
          cx,
          inside ? (end + y(start)) / 2 + 5 : end + (v < 0 ? 17 : -10),
          fmt(v),
          13,
          "middle",
          true,
          inside && j ? "white" : "#111318",
        );
      });
    });
  }
  return (
    '<svg xmlns="http://www.w3.org/2000/svg" role="img" viewBox="0 0 ' +
    width +
    " " +
    height +
    '" font-family="Arial,sans-serif"><title>' +
    esc(c.title ?? c.type) +
    "</title>" +
    body +
    "</svg>"
  );
}
export function report(book: Verified, charts: string[]) {
  const v = book.verification;
  return (
    '<!doctype html><html lang="en"><meta charset="utf-8"><title>Executive Summary</title><style>body{font:16px system-ui;margin:5% auto;max-width:960px;color:#111318}mark{background:#ffd400;padding:6px}svg{width:100%;break-inside:avoid}code{overflow-wrap:anywhere}</style><h1>Executive Summary</h1><mark>Verified ✓</mark> ' +
    v.formulaCount +
    " formulas across " +
    v.sheetCount +
    " sheets" +
    v.assertions
      .map(
        (a) =>
          "<p>✓ " +
          esc(a.label) +
          " · " +
          esc("actual" in a ? a.actual : "") +
          "</p>",
      )
      .join("") +
    charts.join("") +
    "<p>Workbook SHA-256 <code>" +
    v.checksumSha256 +
    "</code></p></html>"
  );
}
