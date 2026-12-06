/**
 * The QRA web app's Excel file: one layout for the blank template, a saved risk
 * register and a file being opened.
 *
 *   Instructions     how to fill the workbook in
 *   Risk Register    project name, contingency allowance, and one row per risk event
 *                    (probability, the impact's distribution and values, and who carries it)
 *   Correlations     a matrix of the same risks (fill in above the diagonal)
 *   Distributions    the distributions an impact can follow and the values each needs
 *   Results          only in a saved file, when there are up-to-date results
 *
 * writeWorkbook and readWorkbook take exceljs as an argument so they run the same
 * in the browser (its ready-made browser build, loaded on first use) and in tests.
 */
import type { Cell, Workbook, Worksheet } from "exceljs";
import { DISTRIBUTIONS, type DistId } from "../shared/distributions";
import type { ResultRow } from "./files";
import {
  ALLOCATIONS, IMPACT_DISTS, MAX_VALUES, blankRisk, padValues, pairKey, parseAmount, riskState, tidyAmount, valueLabels,
  type Allocation, type Correlations, type Project, type RiskEvent,
} from "./model";

export type ExcelModule = { Workbook: new () => Workbook };

const REGISTER = "Risk Register";
const CORRELATIONS = "Correlations";
/** Rows of the register: the table's heading, then the first risk. */
const HEAD_ROW = 6, FIRST_ROW = 7;
/** The matrix on the Correlations sheet: its heading row, then one row per risk; values start in column C. */
const M_HEAD = 4, M_FIRST = 5, M_COL = 3;
/** A blank template has this many rows; a saved file always leaves a few spare. */
const MIN_ROWS = 25, SPARE_ROWS = 5;

export const FONT = "Arial";
export const NAVY = "FF1F4E79";
const INPUT_FILL = "FFFFF2CC"; // light yellow: cells to fill in
const BLUE = "FF0000FF"; // typed-in values
const GREY = "FF7F7F7F";
const thin = { style: "thin" as const, color: { argb: "FFBFBFBF" } };

const riskId = (i: number) => `R${String(i + 1).padStart(2, "0")}`;
const colName = (n: number) => {
  let s = "";
  for (; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + ((n - 1) % 26)) + s;
  return s;
};
const amountFormat = (x: unknown) => (typeof x === "number" && !Number.isInteger(x) ? "#,##0.00" : "#,##0");
const allocationLabel = (a: Allocation) => ALLOCATIONS.find(([id]) => id === a)![1];

/** The lookup sheet of distributions, and its first row of data. */
const DISTS = "Distributions";
const D_FIRST = 5;
/** The register's value columns (G onwards) and their headings: the first three double as min, most likely, max. */
const VALUE_COLS = Array.from({ length: MAX_VALUES }, (_, k) => 7 + k);
const VALUE_HEADINGS = ["Value 1 / Min", "Value 2 / Most likely", "Value 3 / Max", ...Array.from({ length: MAX_VALUES - 3 }, (_, k) => `Value ${k + 4}`)];

/**
 * Each distribution's average as an Excel formula over the cells holding its values, so the
 * register's expected values stay live in Excel. They mirror DISTRIBUTIONS[...].mean; the tests
 * compare the two. For PERT and Triangular, min = max is a fixed impact.
 */
export const EXCEL_MEAN: Record<string, (v: string[]) => string> = {
  PERT: ([a, m, b]) => `IF(${a}=${b},${m},(${a}+4*${m}+${b})/6)`,
  TRIANGULAR: ([a, m, b]) => `IF(${a}=${b},${m},(${a}+${m}+${b})/3)`,
  NORMAL: ([mean]) => mean,
  LOGNORMAL: ([mean]) => mean,
  UNIFORM: ([a, b]) => `(${a}+${b})/2`,
  LOGNORMAL2: ([mu, sigma]) => `EXP(${mu}+${sigma}^2/2)`,
  BETA: ([a, b]) => `${a}/(${a}+${b})`,
  BETAGENERAL: ([a, b, lo, hi]) => `${lo}+(${hi}-${lo})*${a}/(${a}+${b})`,
  GAMMA: ([shape, scale]) => `${shape}*${scale}`,
  ERLANG: ([k, scale]) => `${k}*${scale}`,
  EXPONENTIAL: ([mean]) => mean,
  WEIBULL: ([shape, scale]) => `${scale}*EXP(GAMMALN(1+1/${shape}))`,
  STUDENT: () => "0",
  CHISQ: ([df]) => df,
  LOGISTIC: ([mean]) => mean,
  LOGLOGISTIC: ([scale, shape]) => `(${scale}*PI()/${shape})/SIN(PI()/${shape})`,
  PARETO: ([shape, min]) => `${shape}*${min}/(${shape}-1)`,
  GUMBEL: ([mode, scale]) => `${mode}+${scale}*0.5772156649015329`,
  LAPLACE: ([mean]) => mean,
  RAYLEIGH: ([sigma]) => `${sigma}*SQRT(PI()/2)`,
  BERNOULLI: ([p]) => p,
  BINOMIAL: ([trials, p]) => `${trials}*${p}`,
  POISSON: ([mean]) => mean,
  GEOMETRIC: ([p]) => `(1-${p})/${p}`,
  NEGBINOMIAL: ([r, p]) => `${r}*(1-${p})/${p}`,
  HYPERGEOMETRIC: ([population, successes, sample]) => `${sample}*${successes}/${population}`,
  DUNIFORM: ([a, b]) => `(${a}+${b})/2`,
};
/** A fraction shown as a percentage: 30% is stored as 0.3, and a value like 12.5% needs its decimals shown. */
const percentFormat = (x: unknown) => (typeof x === "number" && !Number.isInteger(Number((x * 100).toPrecision(12))) ? "0.0#%" : "0%");

// ---------------------------------------------------------------------------
// Writing
// ---------------------------------------------------------------------------
function input(c: Cell, fmt?: string) {
  c.font = { name: FONT, size: 10, color: { argb: BLUE } };
  c.fill = { type: "pattern", pattern: "solid", fgColor: { argb: INPUT_FILL } };
  c.border = { top: thin, bottom: thin, left: thin, right: thin };
  if (fmt) c.numFmt = fmt;
}
export function heading(ws: Worksheet, row: number, labels: string[]) {
  labels.forEach((l, i) => {
    const c = ws.getCell(row, i + 1);
    c.value = l;
    c.font = { name: FONT, size: 10, bold: true, color: { argb: "FFFFFFFF" } };
    c.fill = { type: "pattern", pattern: "solid", fgColor: { argb: NAVY } };
    c.alignment = { vertical: "middle", wrapText: true };
  });
  ws.getRow(row).height = 30;
}
export function title(ws: Worksheet, text: string, sub: string) {
  ws.getCell("A1").value = text;
  ws.getCell("A1").font = { name: FONT, size: 14, bold: true, color: { argb: NAVY } };
  ws.getRow(1).height = 26;
  ws.getCell("A2").value = sub;
  ws.getCell("A2").font = { name: FONT, size: 10, italic: true, color: { argb: "FF595959" } };
}
/** A typed amount as a number where it is one; otherwise as typed, so nothing is lost. */
const typed = (text: string, scale = 1): number | string | null => {
  const x = parseAmount(text);
  return x === null ? null : Number.isNaN(x) ? text : Number((x * scale).toPrecision(12));
};

/**
 * The register as a workbook. With an empty project this is the blank template.
 * `results` adds a Results sheet (see resultsRows).
 */
export function writeWorkbook(ExcelJS: ExcelModule, project: Project, results?: ResultRow[]): Workbook {
  const risks = project.risks.filter((r) => riskState(r).kind !== "blank");
  const rowCount = Math.max(MIN_ROWS, risks.length + SPARE_ROWS);
  const last = FIRST_ROW + rowCount - 1;

  const wb = new ExcelJS.Workbook();
  wb.creator = "QRA";
  wb.calcProperties.fullCalcOnLoad = true; // formulas are calculated when Excel opens the file

  // An explicit view on every sheet: without one, Excel ignores the title rows' heights.
  const info = wb.addWorksheet("Instructions", { views: [{ showGridLines: false }] }); // first tab; filled in at the end
  const reg = wb.addWorksheet(REGISTER, { views: [{ state: "frozen", ySplit: HEAD_ROW, xSplit: 2 }] });
  const cor = wb.addWorksheet(CORRELATIONS, { views: [{ state: "frozen", ySplit: M_HEAD, xSplit: 2 }] });
  const dis = wb.addWorksheet(DISTS, { views: [{ state: "frozen", ySplit: D_FIRST - 1 }] });

  // --- Distributions (a lookup table the register's formulas read) -----------------
  const dLast = D_FIRST + IMPACT_DISTS.length - 1;
  title(dis, "Distributions", "The names the Distribution column on the Risk Register sheet takes, and the values each needs. The register's formulas read this sheet: don't change it.");
  dis.columns = [28, 44, 11, 90].map((width) => ({ width }));
  heading(dis, D_FIRST - 1, ["Distribution", "Values to enter", "How many", "What it is"]);
  IMPACT_DISTS.forEach((d, i) => {
    const r = D_FIRST + i;
    dis.getCell(r, 1).value = DISTRIBUTIONS[d].label;
    dis.getCell(r, 2).value = valueLabels(d).join(", ");
    dis.getCell(r, 3).value = valueLabels(d).length;
    dis.getCell(r, 4).value = DISTRIBUTIONS[d].hint;
  });
  const names = `${DISTS}!$A$${D_FIRST}:$A$${dLast}`;
  /** A column of the table for the distribution chosen in row r (blank means PERT). */
  const lookup = (r: number, col: number, otherwise: string) => `IFERROR(VLOOKUP(IF(E${r}="","PERT",E${r}),${DISTS}!$A$${D_FIRST}:$C$${dLast},${col},FALSE),${otherwise})`;

  // --- Risk Register ---------------------------------------------------------
  title(reg, "Risk register", "Fill in the yellow cells. Choose a distribution (blank means PERT) and column F says which values it needs. Rows without a probability and values are ignored.");
  reg.columns = [7, 36, 38, 12, 22, 26, 15, 17, 15, 11, 13, 11, 16, 16, 46].map((width) => ({ width }));
  reg.getCell("B3").value = "Project name";
  reg.getCell("C3").value = project.name.trim() || null;
  input(reg.getCell("C3"));
  reg.getCell("B4").value = "Contingency allowance (optional)";
  reg.getCell("C4").value = typed(project.budget);
  input(reg.getCell("C4"), amountFormat(reg.getCell("C4").value));
  reg.getCell("C4").alignment = { horizontal: "left" };
  heading(reg, HEAD_ROW, [
    "ID", "Risk event", "Cause / description", "Probability", "Distribution", "Values to enter",
    ...VALUE_HEADINGS, "Allocation", "% retained", "Expected value", "Retained expected value", "Check",
  ]);

  let expectedTotal = 0, retainedTotal = 0;
  for (let i = 0; i < rowCount; i++) {
    const r = FIRST_ROW + i;
    const risk: RiskEvent | undefined = risks[i];
    const state = risk ? riskState(risk) : null;
    const cells = VALUE_COLS.map((c) => `${colName(c)}${r}`);
    const valueRange = `${cells[0]}:${cells[cells.length - 1]}`;
    reg.getCell(r, 1).value = riskId(i);
    reg.getCell(r, 1).font = { name: FONT, size: 10, color: { argb: "FF595959" } };
    reg.getCell(r, 2).value = risk?.name.trim() || null;
    reg.getCell(r, 3).value = risk?.notes.trim() || null;
    const chance = risk ? typed(risk.chance, 0.01) : null;
    reg.getCell(r, 4).value = chance;
    reg.getCell(r, 5).value = risk ? DISTRIBUTIONS[risk.dist].label : null;
    // Which values the chosen distribution needs, once the row is started.
    reg.getCell(r, 6).value = {
      formula: `IF(AND(E${r}="",COUNTA(D${r},${valueRange})=0),"",${lookup(r, 2, '"Choose a distribution from the list"')})`,
      result: risk ? valueLabels(risk.dist).join(", ") : undefined,
    };
    reg.getCell(r, 6).font = { name: FONT, size: 10, italic: true, color: { argb: "FF595959" } };
    // Only the values the distribution uses are written.
    VALUE_COLS.forEach((c, k) => (reg.getCell(r, c).value = risk && k < valueLabels(risk.dist).length ? typed(risk.values[k]) : null));
    // Who carries the risk; only a shared one has a percentage.
    const share = risk?.allocation === "shared" ? typed(risk.retained, 0.01) : null;
    reg.getCell(r, 11).value = risk ? allocationLabel(risk.allocation) : null;
    reg.getCell(r, 12).value = share;
    input(reg.getCell(r, 2));
    input(reg.getCell(r, 3));
    input(reg.getCell(r, 4), percentFormat(chance));
    input(reg.getCell(r, 5));
    for (const c of VALUE_COLS) input(reg.getCell(r, c), amountFormat(reg.getCell(r, c).value));
    input(reg.getCell(r, 11));
    input(reg.getCell(r, 12), percentFormat(share));
    reg.getCell(r, 4).dataValidation = {
      type: "decimal", operator: "between", formulae: [0, 1], allowBlank: true, showErrorMessage: true,
      errorTitle: "Probability", error: "Enter a probability from 0% to 100%.",
    };
    reg.getCell(r, 5).dataValidation = {
      type: "list", formulae: [names], allowBlank: true, showErrorMessage: true,
      errorTitle: "Distribution", error: "Choose a distribution from the list (blank means PERT). The Distributions sheet describes each one.",
    };
    reg.getCell(r, 11).dataValidation = {
      type: "list", formulae: ['"Retained,Transferred,Shared"'], allowBlank: true, showErrorMessage: true,
      errorTitle: "Allocation", error: "Choose Retained, Transferred or Shared (blank means Retained).",
    };
    reg.getCell(r, 12).dataValidation = {
      type: "decimal", operator: "between", formulae: [0, 1], allowBlank: true, showErrorMessage: true,
      errorTitle: "% retained", error: "Enter the share the agency keeps, from 0% to 100%.",
    };
    // Expected value = probability x the distribution's average (for PERT and Triangular, the value itself when min = max).
    const mean = state?.kind === "ok" ? state.mean : undefined;
    const kept = state?.kind === "ok" ? state.mean * state.share : undefined;
    if (mean !== undefined) expectedTotal += mean;
    if (kept !== undefined) retainedTotal += kept;
    const needed = lookup(r, 3, "3");
    const averages = IMPACT_DISTS.map((d) => EXCEL_MEAN[d](cells)).join(",");
    reg.getCell(r, 13).value = {
      formula:
        `IF(OR(COUNT(D${r})=0,COUNT(${valueRange})<${needed}),"",` +
        `IFERROR(D${r}*CHOOSE(IFERROR(MATCH(IF(E${r}="","PERT",E${r}),${names},0),1),${averages}),""))`,
      result: mean,
    };
    // The part the agency keeps: all of it unless the risk is transferred (none) or shared (its percentage).
    reg.getCell(r, 14).value = {
      formula: `IF(M${r}="","",M${r}*IF(K${r}="Transferred",0,IF(OR(K${r}="Shared",AND(K${r}="",L${r}<>"")),L${r},1)))`,
      result: kept,
    };
    const threePoint = `OR(E${r}="",E${r}="PERT",E${r}="Triangular")`;
    reg.getCell(r, 15).value = {
      formula:
        `IF(COUNTA(D${r},${valueRange})=0,"",IF(COUNT(D${r})=0,"Check: enter the probability",` +
        `IF(OR(D${r}<0,D${r}>1),"Check: probability must be 0% to 100%",` +
        `IF(COUNT(${valueRange})<${needed},"Check: enter "&LOWER(${lookup(r, 2, '"the values"')}),` +
        `IF(AND(${threePoint},NOT(AND(${cells[0]}>=0,${cells[0]}<=${cells[1]},${cells[1]}<=${cells[2]}))),"Check: 0 <= min <= most likely <= max",` +
        `IF(M${r}="","Check: these values don't suit the distribution",` +
        `IF(AND(K${r}="Shared",COUNT(L${r})=0),"Check: enter the % retained",` +
        `IF(AND(COUNT(L${r})=1,OR(L${r}<0,L${r}>1)),"Check: % retained must be 0% to 100%","OK"))))))))`,
      result: state?.kind === "ok" || state?.kind === "off" ? "OK" : undefined,
    };
    for (const c of [13, 14]) reg.getCell(r, c).numFmt = "#,##0";
    for (const c of [13, 14, 15]) reg.getCell(r, c).font = { name: FONT, size: 10 };
  }
  reg.getCell(last + 1, 2).value = "Total";
  reg.getCell(last + 1, 13).value = { formula: `SUM(M${FIRST_ROW}:M${last})`, result: expectedTotal };
  reg.getCell(last + 1, 14).value = { formula: `SUM(N${FIRST_ROW}:N${last})`, result: retainedTotal };
  // What isn't retained is carried by the private partner.
  reg.getCell(last + 2, 2).value = "Transferred expected value";
  reg.getCell(last + 2, 13).value = { formula: `M${last + 1}-N${last + 1}`, result: expectedTotal - retainedTotal };
  for (const c of [13, 14]) reg.getCell(last + 1, c).numFmt = "#,##0";
  reg.getCell(last + 2, 13).numFmt = "#,##0";
  for (const c of [2, 13, 14]) {
    reg.getCell(last + 1, c).font = { name: FONT, size: 10, bold: true };
    reg.getCell(last + 1, c).border = { top: { style: "thin", color: { argb: "FF000000" } }, bottom: { style: "double", color: { argb: "FF000000" } } };
  }
  reg.addConditionalFormatting({
    ref: `O${FIRST_ROW}:O${last}`,
    rules: [{ type: "containsText", operator: "containsText", text: "Check", priority: 1, style: { font: { color: { argb: "FFC00000" }, bold: true } } }],
  });

  // --- Correlations ------------------------------------------------------------
  title(cor, "Correlation matrix", "Fill in the yellow cells only (above the diagonal): -1 to 1 (0 or blank = independent, 1 = always happen together). The grey half copies them: don't type there.");
  cor.getColumn(1).width = 7;
  cor.getColumn(2).width = 36;
  heading(cor, M_HEAD, ["ID", "Risk event", ...Array.from({ length: rowCount }, (_, i) => riskId(i))]);
  for (let i = 0; i < rowCount; i++) {
    const r = M_FIRST + i;
    cor.getColumn(M_COL + i).width = 6.5;
    cor.getCell(M_HEAD, M_COL + i).alignment = { horizontal: "center", vertical: "middle" };
    cor.getCell(r, 1).value = riskId(i);
    cor.getCell(r, 1).font = { name: FONT, size: 10, color: { argb: "FF595959" } };
    // The names follow the Risk Register.
    const from = `'${REGISTER}'!B${FIRST_ROW + i}`;
    cor.getCell(r, 2).value = { formula: `IF(${from}="","",${from})`, result: risks[i]?.name.trim() || undefined };
    cor.getCell(r, 2).font = { name: FONT, size: 10 };
    for (let j = 0; j < rowCount; j++) {
      const c = cor.getCell(r, M_COL + j);
      const x = risks[i] && risks[j] && i !== j ? typed(project.correlations[pairKey(risks[i].id, risks[j].id)] ?? "") : null;
      if (j > i) {
        c.value = x;
        input(c, "0.00");
        c.dataValidation = {
          type: "decimal", operator: "between", formulae: [-1, 1], allowBlank: true, showErrorMessage: true,
          errorTitle: "Correlation", error: "Enter a correlation from -1 to 1.",
        };
      } else if (j === i) {
        c.value = 1;
        c.numFmt = "0";
        c.font = { name: FONT, size: 10, color: { argb: GREY } };
        c.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFD9D9D9" } };
      } else {
        const upper = `${colName(M_COL + i)}${M_FIRST + j}`;
        c.value = { formula: `IF(${upper}="","",${upper})`, result: typeof x === "number" ? x : undefined };
        c.numFmt = "0.00";
        c.font = { name: FONT, size: 10, color: { argb: GREY } };
        // Greyed out: this half fills itself in.
        c.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFEDEDED" } };
        c.border = { top: { style: "thin", color: { argb: "FFFFFFFF" } }, left: { style: "thin", color: { argb: "FFFFFFFF" } } };
      }
      c.alignment = { horizontal: "center" };
    }
  }

  // --- Results (a saved file with up-to-date results) -------------------------------
  if (results?.length) {
    const res = wb.addWorksheet("Results", { views: [{ showGridLines: false }] });
    title(res, "Results", "From the last run in the QRA web app. These are values: they don't change when the register is edited here.");
    res.columns = [{ width: 46 }, { width: 18 }, { width: 18 }, { width: 14 }, { width: 14 }, { width: 30 }];
    results.forEach((row, i) => {
      const r = 4 + i;
      const isHeading = row.length === 1;
      row.forEach((x, c) => {
        const cell = res.getCell(r, c + 1);
        cell.value = typeof x === "number" && !Number.isFinite(x) ? null : x;
        cell.font = isHeading ? { name: FONT, size: 11, bold: true, color: { argb: NAVY } } : { name: FONT, size: 10 };
        if (typeof x === "number") cell.numFmt = Number.isInteger(x) || Math.abs(x) >= 1000 ? "#,##0" : "0.00";
      });
      if (isHeading) res.getCell(r, 1).border = { bottom: { style: "thin", color: { argb: NAVY } } };
    });
  }

  // --- Instructions (first tab) --------------------------------------------------
  info.columns = [{ width: 4 }, { width: 112 }];
  const lines: [string, "h" | "p"][] = [
    ["QRA risk register", "h"],
    ["This workbook holds a risk register for the QRA web app. Fill it in here or in the web app; Open and Save in the web app read and write this same layout.", "p"],
    ["", "p"],
    ["How to use it", "h"],
    ["1. Risk Register sheet: one row per risk event. Enter its probability (e.g. 30%) and the minimum, most likely and maximum cost if it happens (Value 1, 2 and 3).", "p"],
    ["2. Distribution: leave it blank for PERT, or choose another from the list. Column F then says which values that distribution needs, in order. The Distributions sheet describes each one.", "p"],
    ["3. Allocation: who carries the risk. Retained stays with the agency, Transferred is passed to the private partner, and Shared is split: enter the % the agency retains. Blank means Retained.", "p"],
    ["4. Check column O: any row marked 'Check' is incomplete or out of order. A row with nothing in the yellow number cells is ignored.", "p"],
    ["5. Correlations sheet (optional): for risks that tend to happen together, enter a correlation from -1 to 1 where their row and column cross. Use the yellow cells above the diagonal only; the grey half copies them.", "p"],
    ["6. Save the workbook, open the QRA web app, click Open and choose this file. Then run the simulation there.", "p"],
    ["", "p"],
    ["Notes", "h"],
    ["• PERT favours the most likely value; Triangular puts more weight on the extremes. Both take a minimum, most likely and maximum.", "p"],
    ["• With PERT or Triangular, the same value for min, most likely and max is a fixed impact. A probability of 0% leaves the risk out.", "p"],
    ["• The web app checks each distribution's own rules (for example, a standard deviation above 0) when the file is opened.", "p"],
    ["• Correlations: blank or 0 means independent, 1 means the risks always happen together. Without any, P80 and P90 are often too low.", "p"],
    ["• Need more rows? Save from the web app: the file always has spare rows on both sheets. Don't insert rows here, or the two sheets stop lining up.", "p"],
    ["• Yellow cells with blue text are for you to fill in. Everything else is a formula or a label.", "p"],
  ];
  lines.forEach(([text, kind], i) => {
    const c = info.getCell(i + 1, 2);
    c.value = text;
    c.alignment = { wrapText: true, vertical: "top" };
    c.font = kind === "h" ? { name: FONT, size: i === 0 ? 14 : 11, bold: true, color: { argb: NAVY } } : { name: FONT, size: 10 };
    if (i === 0) info.getRow(1).height = 26;
  });

  finishSheets(wb);
  return wb;
}

/** Page setup and the default font for every sheet of a finished workbook. */
export function finishSheets(wb: Workbook) {
  for (const ws of wb.worksheets) {
    ws.pageSetup = { orientation: "landscape", fitToPage: true, fitToWidth: 1, fitToHeight: 0, paperSize: 9 };
    ws.properties.defaultRowHeight = 16;
    // exceljs writes a text descent of 55 by default, which shifts text down and clips titles; Excel's own value is 0.25.
    (ws.properties as { dyDescent?: number }).dyDescent = 0.25;
    ws.eachRow({ includeEmpty: true }, (row) => row.eachCell({ includeEmpty: true }, (c) => (c.font = { name: FONT, size: 10, ...c.font })));
  }
}

// ---------------------------------------------------------------------------
// Reading
// ---------------------------------------------------------------------------
/** A cell as plain text or a number: formulas give their last calculated value. */
function plain(value: unknown): string | number | null {
  if (value == null) return null;
  if (typeof value === "number" || typeof value === "string") return value;
  if (typeof value === "boolean") return value ? 1 : 0;
  if (value instanceof Date) return null;
  const v = value as { result?: unknown; richText?: { text: string }[]; text?: unknown };
  if (v.richText) return v.richText.map((t) => t.text).join("");
  if ("result" in v) return plain(v.result);
  if (typeof v.text === "string") return v.text;
  return null;
}
const asText = (x: string | number | null) => (x === null ? "" : String(x).trim());
const asNumber = (x: string | number | null) => (typeof x === "number" && Number.isFinite(x) ? String(Number(x.toPrecision(12))) : asText(x));
const ID = /^R\d+$/i;
/** Distributions by the name a file may give them: the label on the Distributions sheet, or the short id. */
const DIST_BY_NAME = new Map<string, DistId>(IMPACT_DISTS.flatMap((d): [string, DistId][] => [[DISTRIBUTIONS[d].label.toLowerCase(), d], [d.toLowerCase(), d]]));

/** min, likely and max are the first three values (their columns are also headed Value 1, 2 and 3); v4 is the fourth. */
type Key = "id" | "chance" | "min" | "likely" | "max" | "v4" | "dist" | "allocation" | "retained" | "name" | "notes";
// The number columns are matched before the name, so "Min impact" isn't taken as a name or a description.
const COLUMNS: [Key, RegExp][] = [
  ["id", /^(id|ref|no\.?|#)$/i],
  ["chance", /prob|chance|likelihood/i],
  ["min", /^(min|low|value 1)/i],
  ["likely", /most likely|^likely|^ml\b|^mode|^value 2/i],
  ["max", /^(max|high|value 3)/i],
  ["v4", /^value 4/i],
  ["dist", /^(shape|distribution)/i],
  ["allocation", /^(allocation|allocated|held by)/i],
  ["retained", /^(% ?retained|retained ?%|retained \(%\)|share retained)/i],
  ["name", /risk|event|item|name|title/i],
  ["notes", /cause|descr|note|basis|comment/i],
];

/** Finds the register by its heading row: each column is the first unused one whose heading matches. */
function findRegister(ws: Worksheet): { headerRow: number; cols: Partial<Record<Key, number>> } | null {
  for (let r = 1; r <= Math.min(ws.rowCount, 30); r++) {
    const row = ws.getRow(r);
    const cols: Partial<Record<Key, number>> = {};
    const used = new Set<number>();
    for (const [key, pattern] of COLUMNS) {
      for (let c = 1; c <= Math.min(row.cellCount, 40); c++) {
        if (used.has(c)) continue;
        const h = plain(row.getCell(c).value);
        if (typeof h === "string" && pattern.test(h.trim())) {
          cols[key] = c;
          used.add(c);
          break;
        }
      }
    }
    if ((["chance", "min", "likely", "max"] as Key[]).every((k) => cols[k] !== undefined)) return { headerRow: r, cols };
  }
  return null;
}

export interface Opened {
  /** Project name from the file, when it has one. */
  name: string;
  /** Contingency allowance from the file, as it would be typed. */
  budget: string;
  risks: RiskEvent[];
  correlations: Correlations;
  /** What was read, for the confirmation message. */
  summary: string;
}

/**
 * Reads a workbook written by writeWorkbook. It also reads other workbooks with a
 * risk register laid out the same way (headings Probability / Min / Most likely /
 * Max), such as the QRA template; cost sheets and anything else are ignored.
 */
export function readWorkbook(wb: Workbook): Opened {
  const out: Opened = { name: "", budget: "", risks: [], correlations: {}, summary: "" };
  /** The ID each risk has in the file (R01, ...), to match the correlation matrix. */
  const byFileId = new Map<string, string>();
  const sources: string[] = [];
  let unknownDists = 0;

  for (const ws of wb.worksheets) {
    const table = findRegister(ws);
    if (!table) continue;
    const { cols, headerRow } = table;
    const cell = (r: number, key: Key) => (cols[key] === undefined ? null : plain(ws.getRow(r).getCell(cols[key]!).value));
    // Project name and allowance sit above the table, each beside its label.
    for (let r = 1; r < headerRow; r++) {
      for (let c = 1; c <= Math.min(ws.getRow(r).cellCount, 10); c++) {
        const label = plain(ws.getRow(r).getCell(c).value);
        if (typeof label !== "string") continue;
        const beside = plain(ws.getRow(r).getCell(c + 1).value);
        if (/^project name/i.test(label.trim()) && !out.name) out.name = asText(beside);
        if (/^contingency allowance/i.test(label.trim()) && !out.budget) out.budget = tidyAmount(asNumber(beside));
      }
    }
    let found = 0;
    for (let r = headerRow + 1; r <= ws.rowCount; r++) {
      const name = asText(cell(r, "name"));
      const numbers = [cell(r, "min"), cell(r, "likely"), cell(r, "max"), cell(r, "v4")];
      const p = cell(r, "chance");
      if (/^(sub)?total\b/i.test(name)) continue;
      // A row with no numbers is a spare row, or a note under the table.
      if ([p, ...numbers].every((x) => typeof x !== "number")) continue;
      // The distribution by its name in the file (blank means PERT). A name that isn't in the list is read as PERT and counted.
      const distName = asText(cell(r, "dist")).toLowerCase();
      const dist: DistId = DIST_BY_NAME.get(distName) ?? "PERT";
      if (distName && !DIST_BY_NAME.has(distName)) unknownDists++;
      const values = padValues(numbers.map((x) => tidyAmount(asNumber(x))));
      // Excel stores 30% as 0.3; a number above 1 is already a percentage.
      const chance = typeof p === "number" ? String(Number((p <= 1 ? p * 100 : p).toPrecision(12))) : asText(p).replace(/%$/, "");
      // Allocation: the label when there is one; otherwise read off the percentage (a file without either is all retained).
      const kept = cell(r, "retained");
      const keptPercent = typeof kept === "number" ? Number((kept <= 1 ? kept * 100 : kept).toPrecision(12)) : parseAmount(asText(kept));
      const label = asText(cell(r, "allocation"));
      const allocation: Allocation =
        /^trans/i.test(label) ? "transferred" : /^shar/i.test(label) ? "shared" : /^ret/i.test(label) ? "retained"
        : keptPercent === null || Number.isNaN(keptPercent) || keptPercent === 100 ? "retained" : keptPercent === 0 ? "transferred" : "shared";
      const retained = allocation === "shared" && keptPercent !== null ? (Number.isNaN(keptPercent) ? asText(kept) : String(keptPercent)) : "";
      const risk: RiskEvent = { ...blankRisk(), name, notes: asText(cell(r, "notes")), chance, dist, values, allocation, retained };
      out.risks.push(risk);
      const fileId = asText(cell(r, "id")).toUpperCase() || `R${String(r - headerRow).padStart(2, "0")}`;
      if (!byFileId.has(fileId)) byFileId.set(fileId, risk.id);
      found++;
    }
    if (found) sources.push(`${found} risk event${found === 1 ? "" : "s"} from ${ws.name}`);
  }

  // The correlation matrix: a row of IDs across the top, the same IDs down the side.
  let pairs = 0;
  for (const ws of wb.worksheets) {
    let headRow = 0;
    const colOf = new Map<string, number>();
    for (let r = 1; r <= Math.min(ws.rowCount, 12) && !headRow; r++) {
      const row = ws.getRow(r);
      colOf.clear();
      for (let c = 1; c <= row.cellCount; c++) {
        const h = asText(plain(row.getCell(c).value)).toUpperCase();
        if (ID.test(h) && !colOf.has(h)) colOf.set(h, c);
      }
      if (colOf.size >= 2) headRow = r;
    }
    if (!headRow) continue;
    const firstCol = Math.min(...colOf.values());
    const rowOf = new Map<string, number>();
    for (let r = headRow + 1; r <= ws.rowCount; r++) {
      for (let c = 1; c < firstCol; c++) {
        const label = asText(plain(ws.getRow(r).getCell(c).value)).toUpperCase();
        if (ID.test(label) && !rowOf.has(label)) rowOf.set(label, r);
      }
    }
    const value = (a: string, b: string) => {
      const r = rowOf.get(a), c = colOf.get(b);
      const x = r && c ? plain(ws.getRow(r).getCell(c).value) : null;
      return typeof x === "number" && Number.isFinite(x) ? x : null;
    };
    const ids = [...byFileId.keys()];
    ids.forEach((a, i) =>
      ids.slice(i + 1).forEach((b) => {
        // Either half of the matrix will do.
        const x = value(a, b) ?? value(b, a);
        if (x === null || x === 0) return;
        out.correlations[pairKey(byFileId.get(a)!, byFileId.get(b)!)] = String(Number(x.toPrecision(12)));
        pairs++;
      }),
    );
    break;
  }
  if (pairs) sources.push(`${pairs} correlation${pairs === 1 ? "" : "s"}`);
  if (unknownDists) sources.push(`${unknownDists} row${unknownDists === 1 ? "" : "s"} with a distribution name that isn't in the list, read as PERT`);
  out.summary = sources.join(", ");
  return out;
}

// ---------------------------------------------------------------------------
// In the browser
// ---------------------------------------------------------------------------
export const XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";

/** exceljs is large, so it's only downloaded when a file is first opened or saved. */
export async function loadExcel(): Promise<ExcelModule> {
  const mod = (await import("exceljs/dist/exceljs.min.js")) as unknown as { default?: ExcelModule } & ExcelModule;
  return mod.default ?? mod;
}

/** The register (and results, when given) as an .xlsx file. An empty project gives the blank template. */
export async function excelFile(project: Project, results?: ResultRow[]): Promise<Blob> {
  const wb = writeWorkbook(await loadExcel(), project, results);
  return new Blob([await wb.xlsx.writeBuffer()], { type: XLSX });
}

export async function openExcel(file: File): Promise<Opened> {
  if (/\.xls$/i.test(file.name)) throw new Error("Old .xls files can't be read. Save the workbook as .xlsx first.");
  const ExcelJS = await loadExcel();
  const wb = new ExcelJS.Workbook();
  try {
    await wb.xlsx.load(await file.arrayBuffer());
  } catch {
    throw new Error(`${file.name} couldn't be read as an Excel workbook (.xlsx).`);
  }
  const found = readWorkbook(wb);
  if (!found.risks.length) {
    throw new Error(
      `${file.name} has no risk events yet. Fill in the Risk Register sheet (probability, min, most likely and max impact), save it, and open it again. Use Template for a blank file.`,
    );
  }
  return found;
}
