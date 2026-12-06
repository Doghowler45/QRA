/**
 * The results as an Excel report: a Summary sheet with the headline figures and
 * native Excel charts, then Statistics, Risks, and the data behind the charts.
 *
 * exceljs writes the sheets but can't create charts, so the charts are added
 * afterwards: addCharts opens the finished .xlsx (a zip of XML parts) and writes
 * the chart and drawing parts into it. They are ordinary Excel charts that read
 * their values from the "Chart data" sheet, so they can be restyled or copied
 * into a report like any other.
 *
 * buildResultsWorkbook and addCharts take exceljs and JSZip as arguments so they
 * run the same in the browser and in tests.
 */
import type { Workbook, Worksheet } from "exceljs";
import type JSZip from "jszip";
import { probBelow } from "../charts/charts";
import type { OutputResult, RunResult } from "../shared/risk";
import { FONT, NAVY, XLSX, finishSheets, heading, loadExcel, title, type ExcelModule } from "./excelFile";
import { PERCENTILES, percentile } from "./files";
import { DISTRIBUTIONS } from "../shared/distributions";
import { ALLOCATIONS, parseAmount, riskState, valueLabels, type Project } from "./model";

const SUMMARY = "Summary";
const DATA = "Chart data";
/** One colour per output, in a fixed order (total, retained, transferred): the chart palette's first three. */
const SERIES_COLOURS = ["2A78D6", "EB6834", "1BAF7A"];
const GRID = "E6E8EB", AXIS = "C5CAD1", TEXT = "595959";
const MONEY = "#,##0";
/** Axis labels for amounts up to `max`: whole thousands or millions once the numbers are long, so band edges like 128,324 read as 128K. */
const axisMoney = (max: number) => (Math.abs(max) >= 20_000_000 ? '#,##0.0,,"M"' : Math.abs(max) >= 20_000 ? '#,##0,"K"' : MONEY);

// ---------------------------------------------------------------------------
// Chart descriptions
// ---------------------------------------------------------------------------
/** Where a chart sits on the sheet: zero-based cell positions of its top-left and bottom-right corners. */
interface Anchor { col: number; row: number; toCol: number; toRow: number }

/** Lines through (x, y) points: the S-curve. */
interface CurveChart {
  kind: "curve";
  title: string;
  series: { name: string; x: string; y: string; colour: string }[];
  xFormat: string;
  anchor: Anchor;
}
/** Columns (upright) or bars (sideways) over categories. */
interface BarChart {
  kind: "columns" | "bars";
  title: string;
  categories: string;
  series: { name: string; values: string; colour: string }[];
  valueFormat: string;
  /** Gap between bars as a percentage of their width (small for a histogram). */
  gap: number;
  /** Show every nth category label (a histogram has too many to show all). */
  labelEvery?: number;
  categoryFormat?: string;
  anchor: Anchor;
}
export type ChartSpec = CurveChart | BarChart;

const colName = (n: number) => {
  let s = "";
  for (; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + ((n - 1) % 26)) + s;
  return s;
};
/** An absolute range on a sheet, e.g. 'Chart data'!$B$4:$B$204 (rows and columns counted from 1). */
const range = (sheet: string, col: number, row1: number, row2: number, col2 = col) =>
  `'${sheet.replace(/'/g, "''")}'!$${colName(col)}$${row1}:$${colName(col2)}$${row2}`;

// ---------------------------------------------------------------------------
// The sheets
// ---------------------------------------------------------------------------
const pct = (ws: Worksheet, row: number, col: number, x: number | null | undefined) => {
  ws.getCell(row, col).value = x ?? null;
  ws.getCell(row, col).numFmt = "0%";
};
const money = (ws: Worksheet, row: number, col: number, x: number | null | undefined) => {
  ws.getCell(row, col).value = typeof x === "number" && Number.isFinite(x) ? x : null;
  ws.getCell(row, col).numFmt = MONEY;
};
const note = (ws: Worksheet, row: number, text: string) => {
  ws.getCell(row, 1).value = text;
  ws.getCell(row, 1).font = { name: FONT, size: 9, italic: true, color: { argb: `FF${TEXT}` } };
};
const rule = (ws: Worksheet, row: number, cols: number) => {
  for (let c = 1; c <= cols; c++) ws.getCell(row, c).border = { bottom: { style: "hair", color: { argb: "FFBFBFBF" } } };
};

/**
 * The report's sheets, and the charts to add to its Summary sheet with addCharts.
 * `expected` is the expected value behind each output, by its name; `when` is the date shown on the report.
 */
export function buildResultsWorkbook(ExcelJS: ExcelModule, project: Project, result: RunResult, expected: Record<string, number>, when: Date): { wb: Workbook; charts: ChartSpec[] } {
  const outs = result.outputs;
  const total = outs[0];
  const s = result.settings;
  const wb = new ExcelJS.Workbook();
  wb.creator = "QRA";

  // --- Summary -------------------------------------------------------------------
  const sum = wb.addWorksheet(SUMMARY, { views: [{ showGridLines: false }] });
  sum.columns = [{ width: 34 }, ...Array.from({ length: 5 }, () => ({ width: 16 })), ...Array.from({ length: 6 }, () => ({ width: 14 }))];
  title(
    sum,
    project.name.trim() ? `QRA results: ${project.name.trim()}` : "QRA results",
    `${s.iterations.toLocaleString("en-US")} iterations · ${s.sampling === "lhs" ? "Latin Hypercube" : "Monte Carlo"} sampling · seed ${s.seed} · ` +
      `${when.toLocaleDateString("en-GB", { day: "numeric", month: "long", year: "numeric" })}`,
  );
  const allowance = parseAmount(project.budget);
  const hasAllowance = allowance !== null && !Number.isNaN(allowance);
  const HEAD = 4;
  heading(sum, HEAD, ["", "Expected value", "Mean (simulated)", "P50", "P80", "P90", ...(hasAllowance ? ["Chance within allowance"] : [])]);
  for (let c = 2; c <= 7; c++) sum.getCell(HEAD, c).alignment = { horizontal: "right", vertical: "middle", wrapText: true };
  outs.forEach((o, i) => {
    const r = HEAD + 1 + i;
    sum.getCell(r, 1).value = o.name;
    money(sum, r, 2, expected[o.name]);
    money(sum, r, 3, o.stats.mean);
    money(sum, r, 4, o.stats.percentiles.p50);
    money(sum, r, 5, o.stats.percentiles.p80);
    money(sum, r, 6, o.stats.percentiles.p90);
    if (hasAllowance) pct(sum, r, 7, probBelow(o.quantiles, allowance));
    rule(sum, r, hasAllowance ? 7 : 6);
    if (i === 0) for (let c = 1; c <= 7; c++) sum.getCell(r, c).font = { name: FONT, size: 10, bold: true };
  });
  let row = HEAD + 1 + outs.length;
  if (hasAllowance) note(sum, row++, `Contingency allowance: ${allowance.toLocaleString("en-US")}. "Chance within allowance" is the chance each figure is at or below it.`);
  if (outs.length > 1) note(sum, row++, "Expected values add up to the total. P50, P80 and P90 don't: the retained and transferred parts rarely have a bad outcome in the same iteration.");
  note(sum, row++, "P80 is the cost that 80% of the simulated outcomes were at or below. The charts read their values from the Chart data sheet.");

  // --- Statistics ----------------------------------------------------------------
  const st = wb.addWorksheet("Statistics", { views: [{ state: "frozen", ySplit: 4, xSplit: 1 }] });
  st.columns = [{ width: 44 }, ...outs.map(() => ({ width: 20 }))];
  title(st, "Statistics", "Every figure is from the simulated iterations, except the expected value (chance × average impact, added up).");
  heading(st, 4, ["Statistic", ...outs.map((o) => o.name)]);
  outs.forEach((_, i) => (st.getCell(4, 2 + i).alignment = { horizontal: "right", vertical: "middle", wrapText: true }));
  const stats: [string, (o: OutputResult) => number | undefined, string][] = [
    ["Expected value", (o) => expected[o.name], MONEY],
    ["Mean", (o) => o.stats.mean, MONEY],
    ["Mean: 95% confidence, plus or minus", (o) => o.stats.meanCI, MONEY],
    ["Standard deviation", (o) => o.stats.sd, MONEY],
    ["Minimum", (o) => o.stats.min, MONEY],
    ...PERCENTILES.map((n): [string, (o: OutputResult) => number, string] => [`P${n}${n === 50 ? " (median)" : ""}`, (o) => percentile(o, n), MONEY]),
    ["Maximum", (o) => o.stats.max, MONEY],
    ["Mean of the highest 10%", (o) => o.stats.highTailMean, MONEY],
    ["Skewness (above 0: a longer tail of high costs)", (o) => o.stats.skewness, "0.00"],
    ["Kurtosis (above 0: more extreme results than a bell curve)", (o) => o.stats.kurtosis, "0.00"],
    ["Iterations", (o) => o.stats.n, MONEY],
  ];
  stats.forEach(([label, value, format], i) => {
    const r = 5 + i;
    st.getCell(r, 1).value = label;
    outs.forEach((o, j) => {
      const x = value(o);
      st.getCell(r, 2 + j).value = typeof x === "number" && Number.isFinite(x) ? x : null;
      st.getCell(r, 2 + j).numFmt = format;
    });
    rule(st, r, 1 + outs.length);
  });

  // --- Risks ---------------------------------------------------------------------
  const rk = wb.addWorksheet("Risks", { views: [{ state: "frozen", ySplit: 4, xSplit: 1 }] });
  rk.columns = [38, 13, 11, 12, 20, 46, 15, 15, 14, 14, 13, 14, 13].map((width) => ({ width }));
  title(rk, "Risks", `As entered, and what each took in the run. The last two columns show how much each drives the ${total.name.toLowerCase()}.`);
  heading(rk, 4, [
    "Risk event", "Allocation", "% retained", "Probability", "Distribution", "Impact if it happens", "Expected value",
    "Simulated mean", "Simulated P10", "Simulated P90", "Happened in", "Rank correlation", "Share of variance",
  ]);
  for (let c = 2; c <= 13; c++) rk.getCell(4, c).alignment = { horizontal: [2, 5, 6].includes(c) ? "left" : "right", vertical: "middle", wrapText: true };
  const amount = (x: number) => (Number.isInteger(x) ? x.toLocaleString("en-US") : x.toLocaleString("en-US", { maximumFractionDigits: 4 }));
  // The run's inputs are the simulated risks in register order; the register's own columns are added when the two line up.
  const simulated = project.risks.map((risk, i) => ({ risk, name: risk.name.trim() || `Risk ${i + 1}`, state: riskState(risk) })).filter((x) => x.state.kind === "ok");
  const lined = simulated.length === result.inputs.length && simulated.every((x, i) => x.name === result.inputs[i].name);
  result.inputs.forEach((inp, i) => {
    const r = 5 + i;
    const entered = lined ? simulated[i] : undefined;
    const st2 = entered?.state.kind === "ok" ? entered.state : undefined;
    const drive = total.sensitivity.find((d) => d.cell === inp.cell && d.name === inp.name);
    rk.getCell(r, 1).value = inp.name;
    if (entered && st2) {
      rk.getCell(r, 2).value = ALLOCATIONS.find(([id]) => id === entered.risk.allocation)![1];
      pct(rk, r, 3, st2.share);
      pct(rk, r, 4, st2.chance);
      rk.getCell(r, 4).numFmt = Number.isInteger(Number((st2.chance * 100).toPrecision(12))) ? "0%" : "0.0#%";
      rk.getCell(r, 5).value = DISTRIBUTIONS[entered.risk.dist].label;
      // The distribution's values with their names, e.g. "Min 50,000, Most likely 90,000, Max 180,000".
      rk.getCell(r, 6).value = valueLabels(entered.risk.dist).map((label, k) => `${label} ${amount(st2.params[k])}`).join(", ");
      money(rk, r, 7, st2.mean);
    }
    money(rk, r, 8, inp.sampled?.mean);
    money(rk, r, 9, inp.sampled?.p10);
    money(rk, r, 10, inp.sampled?.p90);
    pct(rk, r, 11, inp.sampled?.occurred);
    rk.getCell(r, 12).value = drive?.correlation ?? null;
    rk.getCell(r, 12).numFmt = "0.00";
    pct(rk, r, 13, drive?.share);
    rule(rk, r, 13);
  });

  // --- Chart data ------------------------------------------------------------------
  const cd = wb.addWorksheet(DATA);
  title(cd, "Chart data", "The values behind the charts on the Summary sheet. Changing these changes the charts.");
  const charts: ChartSpec[] = [];
  const top = row + 1; // charts start under the notes (zero-based row = the row after a blank one)
  const H = 19; // rows per chart

  // S-curve: the chance of being at or below each value, for every output.
  const FIRST = 5;
  heading(cd, 4, ["Chance at or below", ...outs.map((o) => o.name)]);
  cd.getColumn(1).width = 18;
  outs.forEach((o, j) => {
    cd.getColumn(2 + j).width = 18;
    o.quantiles.forEach((q, i) => {
      if (j === 0) pct(cd, FIRST + i, 1, i / (o.quantiles.length - 1));
      money(cd, FIRST + i, 2 + j, q);
    });
  });
  for (let i = 0; i < total.quantiles.length; i++) cd.getCell(FIRST + i, 1).numFmt = "0.0%";
  const lastQ = FIRST + total.quantiles.length - 1;
  charts.push({
    kind: "curve",
    title: outs.length > 1 ? "Chance of the risk cost being at or below" : `Chance of the ${total.name.toLowerCase()} being at or below`,
    series: outs.map((o, j) => ({ name: o.name, x: range(DATA, 2 + j, FIRST, lastQ), y: range(DATA, 1, FIRST, lastQ), colour: SERIES_COLOURS[j % SERIES_COLOURS.length] })),
    xFormat: MONEY,
    anchor: { col: 0, row: top, toCol: 3, toRow: top + H },
  });

  // Histogram of the total: the share of iterations in each band.
  const hc = 3 + outs.length; // a blank column after the curve
  heading(cd, 4, [...Array.from({ length: hc - 1 }, (_, i) => String(cd.getCell(4, i + 1).value ?? "")), "From", "To", "Share of iterations"]);
  cd.getCell(4, hc - 1).fill = { type: "pattern", pattern: "none" };
  const bins = total.histogram.counts.length, width = (total.histogram.to - total.histogram.from) / bins;
  total.histogram.counts.forEach((count, i) => {
    money(cd, FIRST + i, hc, total.histogram.from + i * width);
    money(cd, FIRST + i, hc + 1, total.histogram.from + (i + 1) * width);
    cd.getCell(FIRST + i, hc + 2).value = total.stats.n ? count / total.stats.n : 0;
    cd.getCell(FIRST + i, hc + 2).numFmt = "0.0%";
  });
  for (const c of [hc, hc + 1, hc + 2]) cd.getColumn(c).width = 18;
  charts.push({
    kind: "columns",
    title: `Distribution of the ${total.name.toLowerCase()}`,
    categories: range(DATA, hc, FIRST, FIRST + bins - 1),
    series: [{ name: "Share of iterations", values: range(DATA, hc + 2, FIRST, FIRST + bins - 1), colour: SERIES_COLOURS[0] }],
    valueFormat: "0%",
    gap: 8,
    labelEvery: 5,
    categoryFormat: axisMoney(total.histogram.to),
    anchor: { col: 3, row: top, toCol: 8, toRow: top + H },
  });

  // Drivers of the total: the ten biggest, smallest first so the biggest bar is at the top.
  const dc = hc + 4;
  const drivers = total.sensitivity.slice(0, 10).reverse();
  cd.getCell(4, dc).value = "Risk";
  cd.getCell(4, dc + 1).value = "Rank correlation";
  for (const c of [dc, dc + 1]) Object.assign(cd.getCell(4, c), { font: cd.getCell(4, 1).font, fill: cd.getCell(4, 1).fill, alignment: cd.getCell(4, 1).alignment });
  cd.getColumn(dc).width = 38;
  cd.getColumn(dc + 1).width = 18;
  drivers.forEach((d, i) => {
    cd.getCell(FIRST + i, dc).value = d.name;
    cd.getCell(FIRST + i, dc + 1).value = d.correlation;
    cd.getCell(FIRST + i, dc + 1).numFmt = "0.00";
  });
  if (drivers.length) {
    charts.push({
      kind: "bars",
      title: `What drives the ${total.name.toLowerCase()} (rank correlation)`,
      categories: range(DATA, dc, FIRST, FIRST + drivers.length - 1),
      series: [{ name: "Rank correlation", values: range(DATA, dc + 1, FIRST, FIRST + drivers.length - 1), colour: SERIES_COLOURS[0] }],
      valueFormat: "0.0",
      gap: 60,
      anchor: { col: 0, row: top + H + 1, toCol: 3, toRow: top + 2 * H + 1 },
    });
  }

  // Retained against transferred at each confidence level, straight from the Summary table.
  if (outs.length > 1) {
    charts.push({
      kind: "columns",
      title: "P50, P80 and P90: total, retained and transferred",
      categories: range(SUMMARY, 4, HEAD, HEAD, 6),
      series: outs.map((o, j) => ({ name: o.name, values: range(SUMMARY, 4, HEAD + 1 + j, HEAD + 1 + j, 6), colour: SERIES_COLOURS[j % SERIES_COLOURS.length] })),
      valueFormat: MONEY,
      gap: 80,
      anchor: { col: 3, row: top + H + 1, toCol: 8, toRow: top + 2 * H + 1 },
    });
  }

  finishSheets(wb);
  return { wb, charts };
}

// ---------------------------------------------------------------------------
// Chart parts (DrawingML), written straight into the .xlsx
// ---------------------------------------------------------------------------
const esc = (s: string) => s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
const line = (colour: string, width = 6350) => `<a:ln w="${width}" cap="rnd"><a:solidFill><a:srgbClr val="${colour}"/></a:solidFill><a:round/></a:ln>`;
const textStyle = (size: number, bold = false) =>
  `<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="${size}" b="${bold ? 1 : 0}"><a:solidFill><a:srgbClr val="${TEXT}"/></a:solidFill></a:defRPr></a:pPr><a:endParaRPr lang="en-US"/></a:p></c:txPr>`;
const chartTitle = (text: string) =>
  `<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="1100" b="1"/></a:pPr><a:r><a:rPr lang="en-US" sz="1100" b="1"/><a:t>${esc(text)}</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title><c:autoTitleDeleted val="0"/>`;
const gridlines = `<c:majorGridlines><c:spPr>${line(GRID)}</c:spPr></c:majorGridlines>`;

/** A value axis. `max` fixes its top (the S-curve stops at 100%). */
const valueAxis = (id: number, crosses: number, position: "l" | "b", format: string, between: "between" | "midCat", grid: boolean, max?: number) =>
  `<c:valAx><c:axId val="${id}"/><c:scaling><c:orientation val="minMax"/>${max !== undefined ? `<c:max val="${max}"/><c:min val="0"/>` : ""}</c:scaling><c:delete val="0"/><c:axPos val="${position}"/>` +
  `${grid ? gridlines : ""}<c:numFmt formatCode="${esc(format)}" sourceLinked="0"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="low"/>` +
  `<c:spPr>${line(AXIS)}</c:spPr>${textStyle(900)}<c:crossAx val="${crosses}"/><c:crosses val="autoZero"/><c:crossBetween val="${between}"/></c:valAx>`;

function chartXml(spec: ChartSpec): string {
  let plot: string;
  if (spec.kind === "curve") {
    const series = spec.series
      .map(
        (s, i) =>
          `<c:ser><c:idx val="${i}"/><c:order val="${i}"/><c:tx><c:v>${esc(s.name)}</c:v></c:tx><c:spPr>${line(s.colour, 22225)}</c:spPr><c:marker><c:symbol val="none"/></c:marker>` +
          `<c:xVal><c:numRef><c:f>${esc(s.x)}</c:f></c:numRef></c:xVal><c:yVal><c:numRef><c:f>${esc(s.y)}</c:f></c:numRef></c:yVal><c:smooth val="0"/></c:ser>`,
      )
      .join("");
    plot =
      `<c:scatterChart><c:scatterStyle val="lineMarker"/><c:varyColors val="0"/>${series}<c:axId val="1001"/><c:axId val="1002"/></c:scatterChart>` +
      valueAxis(1001, 1002, "b", spec.xFormat, "midCat", false) +
      valueAxis(1002, 1001, "l", "0%", "midCat", true, 1);
  } else {
    const sideways = spec.kind === "bars";
    const series = spec.series
      .map(
        (s, i) =>
          `<c:ser><c:idx val="${i}"/><c:order val="${i}"/><c:tx><c:v>${esc(s.name)}</c:v></c:tx><c:spPr><a:solidFill><a:srgbClr val="${s.colour}"/></a:solidFill></c:spPr><c:invertIfNegative val="0"/>` +
          `<c:cat>${spec.categoryFormat ? `<c:numRef><c:f>${esc(spec.categories)}</c:f></c:numRef>` : `<c:strRef><c:f>${esc(spec.categories)}</c:f></c:strRef>`}</c:cat>` +
          `<c:val><c:numRef><c:f>${esc(s.values)}</c:f></c:numRef></c:val></c:ser>`,
      )
      .join("");
    plot =
      `<c:barChart><c:barDir val="${sideways ? "bar" : "col"}"/><c:grouping val="clustered"/><c:varyColors val="0"/>${series}<c:gapWidth val="${spec.gap}"/><c:axId val="2001"/><c:axId val="2002"/></c:barChart>` +
      `<c:catAx><c:axId val="2001"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="${sideways ? "l" : "b"}"/>` +
      `<c:numFmt formatCode="${esc(spec.categoryFormat ?? "General")}" sourceLinked="0"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="low"/>` +
      `<c:spPr>${line(AXIS)}</c:spPr>${textStyle(900)}<c:crossAx val="2002"/><c:crosses val="autoZero"/><c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/>` +
      `${spec.labelEvery ? `<c:tickLblSkip val="${spec.labelEvery}"/>` : ""}<c:noMultiLvlLbl val="0"/></c:catAx>` +
      valueAxis(2002, 2001, sideways ? "b" : "l", spec.valueFormat, "between", true);
  }
  const legend = spec.series.length > 1 ? `<c:legend><c:legendPos val="b"/><c:overlay val="0"/>${textStyle(900)}</c:legend>` : "";
  return (
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">` +
    `<c:roundedCorners val="0"/><c:chart>${chartTitle(spec.title)}<c:plotArea><c:layout/>${plot}</c:plotArea>${legend}<c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/></c:chart>` +
    `<c:spPr><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:ln><a:noFill/></a:ln></c:spPr>` +
    `<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="900"/></a:pPr><a:endParaRPr lang="en-US"/></a:p></c:txPr></c:chartSpace>`
  );
}

function drawingXml(charts: ChartSpec[]): string {
  const corner = (tag: string, col: number, row: number) => `<xdr:${tag}><xdr:col>${col}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${row}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:${tag}>`;
  const frames = charts
    .map(
      (c, i) =>
        `<xdr:twoCellAnchor>${corner("from", c.anchor.col, c.anchor.row)}${corner("to", c.anchor.toCol, c.anchor.toRow)}` +
        `<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="${i + 2}" name="${esc(c.title)}"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>` +
        `<xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart">` +
        `<c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId${i + 1}"/>` +
        `</a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor>`,
    )
    .join("");
  return (
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">${frames}</xdr:wsDr>`
  );
}

const REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const relationships = (items: string) => `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${items}</Relationships>`;

/**
 * Adds charts to one sheet of a finished .xlsx and returns the new file.
 * The sheet must not already have a drawing (exceljs sheets without images don't).
 */
export async function addCharts(Zip: typeof JSZip, xlsx: ArrayBuffer | Uint8Array, sheetName: string, charts: ChartSpec[]): Promise<ArrayBuffer> {
  const zip = await Zip.loadAsync(xlsx);
  const text = async (path: string) => {
    const part = zip.file(path);
    if (!part) throw new Error(`The workbook has no ${path}.`);
    return part.async("string");
  };
  // Which part holds the sheet: workbook.xml names it, workbook.xml.rels says where it is.
  const id = (await text("xl/workbook.xml")).match(new RegExp(`<sheet\\b[^>]*\\bname="${esc(sheetName).replace(/[.*+?^${}()|[\]\\]/g, "\\$&")}"[^>]*\\br:id="([^"]+)"`))?.[1];
  const target = id && (await text("xl/_rels/workbook.xml.rels")).match(new RegExp(`<Relationship\\b[^>]*\\bId="${id}"[^>]*\\bTarget="([^"]+)"`))?.[1];
  if (!target) throw new Error(`The workbook has no sheet called ${sheetName}.`);
  const sheetPath = `xl/${target.replace(/^\/?xl\//, "")}`;
  const sheetFile = sheetPath.split("/").pop()!;
  const relsPath = `xl/worksheets/_rels/${sheetFile}.rels`;

  charts.forEach((c, i) => zip.file(`xl/charts/qraChart${i + 1}.xml`, chartXml(c)));
  zip.file("xl/drawings/qraDrawing1.xml", drawingXml(charts));
  zip.file("xl/drawings/_rels/qraDrawing1.xml.rels", relationships(charts.map((_, i) => `<Relationship Id="rId${i + 1}" Type="${REL}/chart" Target="../charts/qraChart${i + 1}.xml"/>`).join("")));

  // The sheet points at the drawing. <drawing> goes last here: nothing exceljs writes after the page setup has to follow it.
  const link = `<Relationship Id="rIdQraDrawing" Type="${REL}/drawing" Target="../drawings/qraDrawing1.xml"/>`;
  const existing = zip.file(relsPath);
  zip.file(relsPath, existing ? (await existing.async("string")).replace("</Relationships>", `${link}</Relationships>`) : relationships(link));
  const sheet = await text(sheetPath);
  if (sheet.includes("<drawing ")) throw new Error(`${sheetName} already has a drawing.`);
  zip.file(sheetPath, sheet.replace("</worksheet>", `<drawing xmlns:r="${REL}" r:id="rIdQraDrawing"/></worksheet>`));

  const overrides =
    `<Override PartName="/xl/drawings/qraDrawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>` +
    charts.map((_, i) => `<Override PartName="/xl/charts/qraChart${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>`).join("");
  zip.file("[Content_Types].xml", (await text("[Content_Types].xml")).replace("</Types>", `${overrides}</Types>`));
  return zip.generateAsync({ type: "arraybuffer", compression: "DEFLATE" });
}

// ---------------------------------------------------------------------------
// In the browser
// ---------------------------------------------------------------------------
/** The results as an Excel report with charts. exceljs and JSZip are only downloaded when a file is first made. */
export async function resultsExcelFile(project: Project, result: RunResult, expected: Record<string, number>): Promise<Blob> {
  const [ExcelJS, zipModule] = await Promise.all([loadExcel(), import("jszip")]);
  const Zip = ((zipModule as unknown as { default?: typeof JSZip }).default ?? zipModule) as typeof JSZip;
  const { wb, charts } = buildResultsWorkbook(ExcelJS, project, result, expected, new Date());
  return new Blob([await addCharts(Zip, await wb.xlsx.writeBuffer(), SUMMARY, charts)], { type: XLSX });
}
