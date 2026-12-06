/**
 * QRA web app checks (no browser, no server needed):
 *   npx tsx test/qra-test.ts ["path/to/QRA Template v2.xlsx" | -] [folder to write template.xlsx and saved.xlsx into]
 * 1. The example risk register becomes a snapshot the engine accepts, and its results are sensible.
 * 2. Blank rows, 0% risks, fixed impacts, problems and linked risks behave as the table says.
 * 4. The results report: its sheets, figures and chart parts.
 * 3. The Excel file: a saved register opens unchanged, the blank template is empty, and a
 *    template filled in "by hand" is read. With a workbook path: the QRA template's Risk
 *    Register is read too (and its cost sheet ignored).
 */
import ExcelJS from "exceljs";
import JSZip from "jszip";
import { run, iterationsCsv } from "../src/app/core";
import { EXCEL_MEAN, readWorkbook, writeWorkbook } from "../src/app/excelFile";
import { percentile, resultsRows } from "../src/app/files";
import { addCharts, buildResultsWorkbook } from "../src/app/resultsWorkbook";
import { buildModel, emptyProject, exampleProject, expectedByOutput, pairKey, parseAmount, reviveProject, riskState, summarise, blankRisk, padValues, IMPACT_DISTS, OUTPUT_RETAINED, OUTPUT_TOTAL, OUTPUT_TRANSFERRED, type Project } from "../src/app/model";

let failed = 0;
const check = (name: string, ok: boolean, detail = "") => {
  if (!ok) failed++;
  console.log(`${ok ? "ok  " : "FAIL"} ${name}${detail ? `  (${detail})` : ""}`);
};
const near = (a: number, b: number, tol: number) => Math.abs(a - b) <= tol * Math.max(1, Math.abs(b));
const settings = { iterations: 10000, seed: 42, sampling: "lhs" as const };

// --- 1. The example ---------------------------------------------------------
const example = exampleProject();
const totals = summarise(example);
check("six example risks", totals.count === 6 && totals.problems === 0);
// Retained: R01 and R05 in full, half of R03. Transferred: R02, R04, R06 and the other half of R03.
check("expected value splits into retained and transferred", near(totals.retained, 29500 + 12625 + 6500, 1e-9) && near(totals.retained + totals.transferred, totals.expected, 1e-12), `${totals.retained.toFixed(0)} + ${totals.transferred.toFixed(0)}`);
const built = buildModel(example);
check("example has no problems", built.problems.length === 0, built.problems.join("; "));
check("no cost sheet in the model", built.snapshot.sheets.map((s) => s.name).join("|") === "Summary|Risk Register");
const r = run(built.snapshot, settings);
if (!r.ok) {
  check("example runs", false, `${r.error} ${r.details?.join("; ") ?? ""}`);
} else {
  const total = r.outputs[0];
  check("example runs", true, `${r.seconds.toFixed(2)} s, ${r.formulasEvaluated} formulas`);
  check("three outputs: the total, then retained and transferred", r.outputs.map((o) => o.name).join("|") === [OUTPUT_TOTAL, OUTPUT_RETAINED, OUTPUT_TRANSFERRED].join("|"));
  const [, kept, passed] = r.outputs;
  check("retained and transferred means match their expected values", near(kept.stats.mean, totals.retained, 0.01) && near(passed.stats.mean, totals.transferred, 0.01), `${kept.stats.mean.toFixed(0)} / ${passed.stats.mean.toFixed(0)}`);
  check("retained + transferred = total (means, exactly)", near(kept.stats.mean + passed.stats.mean, total.stats.mean, 1e-9));
  check("each part's P80 is below the total's, and they don't simply add up", kept.stats.percentiles.p80 < total.stats.percentiles.p80 && passed.stats.percentiles.p80 < total.stats.percentiles.p80 && kept.stats.percentiles.p80 + passed.stats.percentiles.p80 > total.stats.percentiles.p80);
  check("a transferred risk doesn't drive the retained part", Math.abs(kept.sensitivity.find((d) => d.name === "Rock in excavation")?.correlation ?? 1) < 0.05 && (kept.sensitivity.find((d) => d.name === "Contaminated material found")?.correlation ?? 0) > 0.5);
  check("simulated mean matches the expected value", near(total.stats.mean, totals.expected, 0.005), `${total.stats.mean.toFixed(0)} vs ${totals.expected.toFixed(0)}`);
  check("P50 < P80 < P90", total.stats.percentiles.p50 < total.stats.percentiles.p80 && total.stats.percentiles.p80 < total.stats.percentiles.p90);
  check("never below 0, never above every risk at its maximum", total.stats.min >= 0 && total.stats.max <= 1260000);
  check("six risks sampled", r.inputs.length === 6, String(r.inputs.length));
  const wet = r.inputs.find((i) => i.name === "Wet weather delays");
  check("a 40% risk happens in about 40% of iterations", !!wet?.sampled?.occurred && near(wet.sampled.occurred, 0.4, 0.02), String(wet?.sampled?.occurred));
  const again = run(built.snapshot, settings);
  check("same seed, same result", again.ok && again.outputs[0].stats.percentiles.p80 === total.stats.percentiles.p80);
  const csv = iterationsCsv(r.runId);
  const text = csv ? await csv.text() : "";
  check("iterations CSV has a header and one row per iteration", text.trim().split("\r\n").length === 10001, String(text.trim().split("\r\n").length));
  console.log(`     expected ${totals.expected.toFixed(0)}  P50 ${total.stats.percentiles.p50.toFixed(0)}  P80 ${total.stats.percentiles.p80.toFixed(0)}  P90 ${total.stats.percentiles.p90.toFixed(0)}`);
}

// --- 2. Row rules -----------------------------------------------------------
check('"1,200,000" reads as 1200000', parseAmount("1,200,000") === 1200000);
check('"$ 1 200" reads as 1200', parseAmount("$ 1 200") === 1200);
check('"(500)" reads as -500', parseAmount("(500)") === -500);
check("blank reads as nothing", parseAmount("  ") === null);
check('"abc" is not a number', Number.isNaN(parseAmount("abc")));
const row = (chance: string, min: string, likely: string, max: string, name = "") => ({ ...blankRisk(), name, chance, values: padValues([min, likely, max]) });
check("blank row is left out", riskState(blankRisk()).kind === "blank");
check("named row without numbers is a problem", riskState(row("", "", "", "", "X")).kind === "problem");
check("missing chance is a problem", riskState(row("", "1", "2", "3")).kind === "problem");
check("missing impact is a problem", riskState(row("10", "1", "", "3")).kind === "problem");
check("min above most likely is a problem", riskState(row("10", "5", "4", "9")).kind === "problem");
check("0% risk is off", riskState(row("0", "1", "2", "3")).kind === "off");
check("150% chance is a problem", riskState(row("150", "1", "2", "3")).kind === "problem");
check("negative impact is a problem", riskState(row("10", "-1", "2", "3")).kind === "problem");
const pert = riskState(row("30", "50,000", "90,000", "180,000"));
check("expected value is chance x PERT mean", pert.kind === "ok" && near(pert.mean, 0.3 * (50000 + 4 * 90000 + 180000) / 6, 1e-12));

// Allocation.
const alloc = (allocation: "retained" | "transferred" | "shared", retained = "") => ({ ...row("30", "50,000", "90,000", "180,000", "A"), allocation, retained });
check("retained keeps all, transferred none, shared its percentage", [alloc("retained"), alloc("transferred"), alloc("shared", "40")].map((x) => { const s = riskState(x); return s.kind === "ok" ? s.share : NaN; }).join("|") === "1|0|0.4");
check("the percentage is ignored unless the risk is shared", (riskState(alloc("retained", "abc")) as { share?: number }).share === 1);
check("a shared risk without a percentage is a problem", riskState(alloc("shared")).kind === "problem");
check("a shared risk with 150% is a problem", riskState(alloc("shared", "150")).kind === "problem");
const outputsOf = (risks: Project["risks"]) => { const x = run(buildModel({ ...emptyProject(), risks }).snapshot, settings); return x.ok ? x.outputs : []; };
check("all retained: one output", outputsOf([alloc("retained"), { ...alloc("retained"), name: "B" }]).length === 1);
check("all transferred: one output", outputsOf([alloc("transferred"), { ...alloc("transferred"), name: "B" }]).length === 1);
const quarter = outputsOf([alloc("shared", "25")]);
check("one risk shared 25%: retained is a quarter of the total at every level", quarter.length === 3 && near(quarter[1].stats.percentiles.p90, 0.25 * quarter[0].stats.percentiles.p90, 1e-9) && near(quarter[2].stats.max, 0.75 * quarter[0].stats.max, 1e-9));
check("shared 0% and 100% count as transferred and retained", outputsOf([alloc("shared", "0"), { ...alloc("shared", "100"), name: "B" }]).length === 3 && outputsOf([alloc("shared", "100")]).length === 1);

// Every distribution an impact can follow, with values that suit it.
const SAMPLE: Record<string, number[]> = {
  PERT: [50, 90, 180], TRIANGULAR: [20, 45, 100], NORMAL: [100, 15], LOGNORMAL: [100, 30], UNIFORM: [10, 50], LOGNORMAL2: [4, 0.5], BETA: [2, 5],
  BETAGENERAL: [2, 5, 10, 60], GAMMA: [4, 25], ERLANG: [3, 30], EXPONENTIAL: [80], WEIBULL: [2, 100], STUDENT: [5], CHISQ: [4], LOGISTIC: [100, 10],
  LOGLOGISTIC: [100, 4], PARETO: [3, 50], GUMBEL: [100, 20], LAPLACE: [100, 10], RAYLEIGH: [50], BERNOULLI: [0.3], BINOMIAL: [10, 0.3], POISSON: [3],
  GEOMETRIC: [0.3], NEGBINOMIAL: [3, 0.5], HYPERGEOMETRIC: [50, 10, 5], DUNIFORM: [1, 6],
};
check("27 distributions, each with sample values and an Excel formula for its average", IMPACT_DISTS.length === 27 && IMPACT_DISTS.every((d) => SAMPLE[d] && EXCEL_MEAN[d]), IMPACT_DISTS.filter((d) => !SAMPLE[d] || !EXCEL_MEAN[d]).join(", "));
const everyDist: Project = { ...emptyProject(), name: "Every distribution", risks: IMPACT_DISTS.map((d, i) => ({ ...blankRisk(), name: `Risk on ${d}`, chance: String(20 + i), dist: d, values: padValues(SAMPLE[d].map(String)), allocation: i % 3 === 0 ? ("transferred" as const) : ("retained" as const) })) };
const everyStates = everyDist.risks.map(riskState);
check("each one is accepted", everyStates.every((s) => s.kind === "ok"), everyDist.risks.map((x, i) => (everyStates[i].kind === "ok" ? "" : `${x.dist}: ${JSON.stringify(everyStates[i])}`)).filter(Boolean).join("; "));
const everyRun = run(buildModel(everyDist).snapshot, { ...settings, iterations: 50000 });
check("a register using every distribution runs", everyRun.ok && everyRun.inputs.length === 27, everyRun.ok ? "" : `${everyRun.error} ${everyRun.details?.join("; ") ?? ""}`);
if (everyRun.ok) {
  // Each risk's simulated mean against chance x the distribution's average, allowing for sampling noise where the spread is wide.
  const off = everyRun.inputs.map((inp, i) => { const s = everyStates[i]; const want = s.kind === "ok" ? s.mean : NaN; const scale = Math.max(Math.abs(want), 0.05 * (inp.sampled?.sd ?? 1), 1e-9); return { dist: inp.dist, gap: Math.abs((inp.sampled?.mean ?? NaN) - want) / scale }; });
  const worst = off.reduce((a, b) => (b.gap > a.gap ? b : a));
  check("every risk's simulated mean matches chance x the distribution's average", off.every((o) => o.gap < 0.05), `worst: ${worst.dist} ${(worst.gap * 100).toFixed(1)}%`);
  check("the engine samples the distribution chosen", everyRun.inputs.map((x) => x.dist).join("|") === IMPACT_DISTS.map((d) => (d === "PERT" ? "EVENT" : d)).join("|"));
}
check("a distribution's own rules are applied (standard deviation above 0)", (() => { const s = riskState({ ...blankRisk(), chance: "10", dist: "NORMAL", values: padValues(["100", "0"]) }); return s.kind === "problem" && s.message === "Std dev must be greater than 0."; })());
check("missing values are named", (() => { const s = riskState({ ...blankRisk(), chance: "10", dist: "NORMAL", values: padValues(["100"]) }); return s.kind === "problem" && s.message === "Enter mean and std dev."; })());
check("only PERT and Triangular can be a fixed impact", riskState({ ...blankRisk(), chance: "10", dist: "UNIFORM", values: padValues(["5", "5"]) }).kind === "problem" && riskState({ ...blankRisk(), chance: "10", dist: "TRIANGULAR", values: padValues(["5", "5", "5"]) }).kind === "ok");
check("values a distribution doesn't use are ignored", riskState({ ...blankRisk(), chance: "10", dist: "EXPONENTIAL", values: ["80", "junk", "", ""] }).kind === "ok");

const empty = buildModel(emptyProject());
check("empty register can't run, with a reason", empty.problems.length === 1, empty.problems.join("; "));
check("only 0% risks can't run, with a reason", buildModel({ ...emptyProject(), risks: [row("0", "1", "2", "3", "Never")] }).problems.length === 1);

// A triangular impact, a fixed impact, a certain risk, quotes in a name, an unnamed row, a 0% row.
const mixed = {
  ...emptyProject(),
  risks: [
    { ...row("33.3", "100", "200", "900", 'Claim "A"'), dist: "TRIANGULAR" as const },
    row("10", "5000", "5000", "5000", "Fine"),
    row("100", "1,000", "2,000", "4,000", "Certain"),
    row("50", "10", "20", "40"),
    row("0", "1", "2", "3", "Never"),
  ],
};
const mixedRun = run(buildModel(mixed).snapshot, settings);
check("mixed shapes run", mixedRun.ok, mixedRun.ok ? "" : `${mixedRun.error} ${mixedRun.details?.join("; ") ?? ""}`);
if (mixedRun.ok) {
  check("the 0% risk is left out", mixedRun.inputs.length === 4 && !mixedRun.inputs.some((i) => i.name === "Never"));
  check("unnamed risk gets a default name", mixedRun.inputs.some((i) => i.name === "Risk 4"));
  check("quotes in a name survive", mixedRun.inputs.some((i) => i.name === 'Claim "A"'));
  const fine = mixedRun.inputs.find((i) => i.name === "Fine");
  check("fixed-impact risk is all or nothing", fine?.sampled?.max === 5000 && fine?.sampled?.min === 0, JSON.stringify(fine?.sampled));
  const certain = mixedRun.inputs.find((i) => i.name === "Certain");
  check("a 100% risk always happens", certain?.sampled?.occurred === 1 && (certain?.sampled?.min ?? 0) >= 1000);
}

// Correlations: a strong one between the two biggest risks widens the total.
const [r0, r1, r2, r3] = example.risks.map((x) => x.id);
const linked: Project = { ...example, correlations: { [pairKey(r0, r3)]: "0.9" } };
const linkedBuilt = buildModel(linked);
const matrix = linkedBuilt.snapshot.sheets.find((x) => x.name === "Correlations");
check("only correlated risks go in the engine's matrix", !!matrix && matrix.values.length === 4 && matrix.values[3][2] === 0.9 && matrix.values[2][3] === 0.9, JSON.stringify(matrix?.values));
const linkedRun = run(linkedBuilt.snapshot, settings);
check("correlated register runs", linkedRun.ok, linkedRun.ok ? "" : `${linkedRun.error} ${linkedRun.details?.join("; ") ?? ""}`);
if (linkedRun.ok && r.ok) {
  check("the correlation is applied", linkedRun.correlations.length === 1 && linkedRun.correlations[0].maxDifference < 0.05, JSON.stringify(linkedRun.correlations));
  check("it raises the spread", linkedRun.outputs[0].stats.sd > r.outputs[0].stats.sd * 1.02, `${linkedRun.outputs[0].stats.sd.toFixed(0)} vs ${r.outputs[0].stats.sd.toFixed(0)}`);
}
check("the pair key is the same both ways round", pairKey(r0, r3) === pairKey(r3, r0));
const three = run(buildModel({ ...example, correlations: { [pairKey(r0, r1)]: "0.6", [pairKey(r1, r2)]: "-0.3", [pairKey(r0, r2)]: "0" } }).snapshot, settings);
check("a matrix with different values per pair runs", three.ok && three.correlations[0].inputs.length === 3 && three.correlations[0].maxDifference < 0.05, three.ok ? JSON.stringify(three.correlations) : three.error);
const inconsistent = run(buildModel({ ...example, correlations: { [pairKey(r0, r1)]: "0.95", [pairKey(r1, r2)]: "0.95", [pairKey(r0, r2)]: "-0.95" } }).snapshot, settings);
check("an inconsistent matrix is adjusted, with a warning", inconsistent.ok && inconsistent.correlations[0].adjusted && inconsistent.warnings.some((w) => /nearest valid/.test(w)));
check("0 and blank mean no correlation", !buildModel({ ...example, correlations: { [pairKey(r0, r1)]: "0", [pairKey(r1, r2)]: " " } }).snapshot.sheets.some((x) => x.name === "Correlations"));
check("a correlation above 1 is a problem", buildModel({ ...example, correlations: { [pairKey(r0, r1)]: "1.5" } }).problems.some((p) => /from -1 to 1/.test(p)));
check("text for a correlation is a problem", buildModel({ ...example, correlations: { [pairKey(r0, r1)]: "high" } }).problems.length === 1);
const off = buildModel({ ...example, risks: example.risks.map((x, i) => (i === 1 ? { ...x, chance: "0" } : x)), correlations: { [pairKey(r0, r1)]: "0.5" } });
check("a correlation with a 0% risk is ignored", off.problems.length === 0 && !off.snapshot.sheets.some((x) => x.name === "Correlations"));
const dup = buildModel({ ...example, risks: example.risks.map((x, i) => (i === 2 ? { ...x, name: "Wet weather delays" } : x)), correlations: { [pairKey(r0, r1)]: "0.5" } });
check("a duplicate name among correlated risks is a problem", dup.problems.some((p) => /different names/.test(p)));

// Browser storage.
const revived = reviveProject(JSON.parse(JSON.stringify(linked)));
check("a register stored before allocation is all retained", (() => { const old = reviveProject({ risks: [{ id: "x", name: "Old", chance: "10", min: "1", likely: "2", max: "3", shape: "TRIANGULAR" }] })!.risks[0]; return old.allocation === "retained" && old.dist === "TRIANGULAR" && old.values.join("|") === "1|2|3|"; })());
check("a stored register comes back unchanged", JSON.stringify(revived) === JSON.stringify(linked));
check("something that isn't a register is refused", reviveProject({ hello: 1 }) === null && reviveProject("x") === null);
check("correlations with missing risks are dropped", Object.keys(reviveProject({ ...linked, correlations: { [pairKey("nope", r1)]: "0.5", [pairKey(r0, r1)]: "0.2" } })!.correlations).length === 1);
const fromGroups = reviveProject({ ...example, correlations: undefined, links: [{ id: "g", members: [r0, r1, r2], strength: "0.4" }] })!;
check("a register stored with groups becomes pairs", Object.keys(fromGroups.correlations).length === 3 && fromGroups.correlations[pairKey(r0, r2)] === "0.4");

// --- 3. The Excel file ------------------------------------------------------
/** Writes a workbook to bytes and reads it back, as Save then Open do. */
const roundTrip = async (project: Project, results?: (string | number)[][]) => {
  const bytes = await writeWorkbook(ExcelJS, project, results).xlsx.writeBuffer();
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(bytes);
  return { wb, opened: readWorkbook(wb) };
};
/** A register without its internal ids, to compare what the user sees. */
const visible = (p: { risks: Project["risks"]; correlations: Project["correlations"] }) => {
  const index = new Map(p.risks.map((x, i) => [x.id, i]));
  return JSON.stringify({
    risks: p.risks.map(({ id: _id, ...rest }) => rest),
    pairs: Object.entries(p.correlations).map(([k, v]) => [k.split("|").map((id) => index.get(id)).sort().join("-"), v]).sort(),
  });
};
const full: Project = {
  ...example,
  name: "Road upgrade, stage 2",
  budget: "250,000",
  risks: example.risks.map((x, i) => (i === 1 ? { ...x, dist: "TRIANGULAR" as const, chance: "12.5", values: padValues(["20,000", "45,000.5", "100,000"]) } : i === 4 ? { ...x, name: 'Late change "B"', notes: "", allocation: "shared" as const, retained: "12.5" } : x)),
  correlations: { [pairKey(r0, r3)]: "0.9", [pairKey(r1, r2)]: "-0.25", [pairKey(r2, example.risks[5].id)]: "0.5" },
};
const fullRun = run(buildModel(full).snapshot, settings);
const saved = await roundTrip(full, fullRun.ok ? resultsRows(full, fullRun, expectedByOutput(summarise(full))) : undefined);
check("saved file: sheets", saved.wb.worksheets.map((w) => w.name).join("|") === "Instructions|Risk Register|Correlations|Distributions|Results");
check("saved file opens with the same risks and correlations", visible(saved.opened) === visible(full), saved.opened.summary);
check("saved file keeps the project name and allowance", saved.opened.name === "Road upgrade, stage 2" && saved.opened.budget === "250,000", `${saved.opened.name} / ${saved.opened.budget}`);
check("saved file: what was read is reported", saved.opened.summary === "6 risk events from Risk Register, 3 correlations", saved.opened.summary);
const reopened = run(buildModel({ ...full, risks: saved.opened.risks, correlations: saved.opened.correlations }).snapshot, settings);
check("a reopened file gives the same P80", fullRun.ok && reopened.ok && reopened.outputs[0].stats.percentiles.p80 === fullRun.outputs[0].stats.percentiles.p80);
const reg = saved.wb.getWorksheet("Risk Register")!, cor = saved.wb.getWorksheet("Correlations")!;
check("saved file: probability is a percentage cell", reg.getCell("D7").value === 0.3 && reg.getCell("D7").numFmt === "0%" && reg.getCell("D8").value === 0.125 && reg.getCell("D8").numFmt === "0.0#%");
check("saved file: expected value is a formula with its value", near((reg.getCell("M7").value as { formula?: string; result?: number }).result ?? 0, 29500, 1e-9) && (reg.getCell("M7").value as { formula: string }).formula.startsWith("IF(OR(COUNT(D7)=0"));
check("saved file: distribution, values, allocation and % retained", reg.getCell("E7").value === "PERT" && reg.getCell("E8").value === "Triangular" && reg.getCell("G7").value === 50000 && reg.getCell("H8").value === 45000.5 && reg.getCell("J7").value === null && reg.getCell("K7").value === "Retained" && reg.getCell("L7").value === null && reg.getCell("K8").value === "Transferred" && reg.getCell("K9").value === "Shared" && reg.getCell("L9").value === 0.5 && reg.getCell("L11").value === 0.125 && reg.getCell("L11").numFmt === "0.0#%");
check("saved file: retained expected value", near((reg.getCell("N9").value as { result?: number }).result ?? 0, 6500, 1e-9) && ((reg.getCell("N8").value as { result?: number }).result ?? 0) === 0 && reg.getCell("B33").value === "Transferred expected value");
check("saved file: results list all three outputs", saved.wb.getWorksheet("Results")!.getSheetValues().some((row) => Array.isArray(row) && row[1] === "Statistic" && row[2] === OUTPUT_TOTAL && row[3] === OUTPUT_RETAINED && row[4] === OUTPUT_TRANSFERRED));
check("saved file: 25 rows, with spare ones", reg.getCell("A31").value === "R25" && reg.getCell("B32").value === "Total" && reg.getCell("B13").value === null);
check("saved file: matrix above the diagonal, mirrored below", cor.getCell("F5").value === 0.9 && (cor.getCell("C8").value as { formula?: string; result?: number }).result === 0.9 && cor.getCell("C5").value === 1);
if (fullRun.ok) {
  const t = fullRun.outputs[0], rows = resultsRows(full, fullRun, {});
  check("P70 and P85 sit between their neighbours", percentile(t, 50) < percentile(t, 70) && percentile(t, 70) < percentile(t, 75) && percentile(t, 80) < percentile(t, 85) && percentile(t, 85) < percentile(t, 90), `${percentile(t, 70).toFixed(0)} / ${percentile(t, 85).toFixed(0)}`);
  check("percentiles the engine already gives are used as they are", percentile(t, 80) === t.stats.percentiles.p80 && t.quantiles[160] === t.stats.percentiles.p80);
  check("results rows list P70 and P85", rows.some((x) => x[0] === "P70" && x[1] === percentile(t, 70)) && rows.some((x) => x[0] === "P85" && x[1] === percentile(t, 85)));
}
check("saved file: the mirrored half of the matrix is greyed, the half to fill in is yellow", (cor.getCell("C8").fill as { fgColor?: { argb?: string } }).fgColor?.argb === "FFEDEDED" && (cor.getCell("F5").fill as { fgColor?: { argb?: string } }).fgColor?.argb === "FFFFF2CC");
check("saved file: results sheet has the P80", fullRun.ok && saved.wb.getWorksheet("Results")!.getSheetValues().some((row) => Array.isArray(row) && row[1] === "P80" && row[2] === fullRun.outputs[0].stats.percentiles.p80));

const many: Project = { ...emptyProject(), risks: Array.from({ length: 40 }, (_, i) => ({ ...blankRisk(), name: `Risk number ${i + 1}`, chance: "10", values: padValues(["1,000", "2,000", "5,000"]) })) };
many.correlations = { [pairKey(many.risks[0].id, many.risks[39].id)]: "0.7" };
const manyBack = await roundTrip(many);
check("40 risks: the file grows and opens unchanged", visible(manyBack.opened) === visible(many) && manyBack.wb.getWorksheet("Risk Register")!.getCell("A51").value === "R45");

const blank = await roundTrip(emptyProject());
check("blank template: no risks, no results sheet", blank.opened.risks.length === 0 && !blank.wb.getWorksheet("Results") && blank.wb.worksheets.length === 4);

// A template filled in "by hand": only plain values typed into the yellow cells, with a gap, as Excel would save them.
const hand = writeWorkbook(ExcelJS, emptyProject());
const hreg = hand.getWorksheet("Risk Register")!, hcor = hand.getWorksheet("Correlations")!;
hreg.getCell("C3").value = "Typed in Excel";
[[7, "Flood", 0.1, 60000, 120000, 300000, null], [8, "Protest", 0.05, 10000, 20000, 50000, "Triangular"], [10, "Strike", 0.2, 5000, 5000, 5000, "PERT"]].forEach(([row, name, p, lo, ml, hi, dist]) => {
  hreg.getCell(`B${row}`).value = name;
  hreg.getCell(`D${row}`).value = p;
  hreg.getCell(`E${row}`).value = dist;
  hreg.getCell(`G${row}`).value = lo;
  hreg.getCell(`H${row}`).value = ml;
  hreg.getCell(`I${row}`).value = hi;
});
hreg.getCell("K8").value = "Transferred";
hreg.getCell("L8").value = 0.9; // ignored: the label says transferred
hreg.getCell("L10").value = 0.4; // no label, a percentage: shared
// A distribution other than PERT, typed in Excel: a normal impact (mean, standard deviation), and one misspelt.
hreg.getCell("B14").value = "Price rise";
hreg.getCell("D14").value = 0.5;
hreg.getCell("E14").value = "normal";
hreg.getCell("G14").value = 40000;
hreg.getCell("H14").value = 8000;
hreg.getCell("B15").value = "Misspelt";
hreg.getCell("D15").value = 0.1;
hreg.getCell("E15").value = "Trianguler";
hreg.getCell("G15").value = 1;
hreg.getCell("H15").value = 2;
hreg.getCell("I15").value = 3;
hreg.getCell("B12").value = "Named but not filled in"; // no numbers: ignored
hcor.getCell("F5").value = 0.6; // R01 x R04 (the row-10 risk), above the diagonal
const hbytes = await hand.xlsx.writeBuffer();
const hwb = new ExcelJS.Workbook();
await hwb.xlsx.load(hbytes);
const typedIn = readWorkbook(hwb);
check("hand-filled template: the risks typed in, the gap and the unfilled row skipped", typedIn.risks.map((x) => x.name).join("|") === "Flood|Protest|Strike|Price rise|Misspelt", typedIn.risks.map((x) => x.name).join("|"));
check("hand-filled template: allocation", typedIn.risks.slice(0, 3).map((x) => `${x.allocation}:${x.retained}`).join("|") === "retained:|transferred:|shared:40", typedIn.risks.map((x) => `${x.allocation}:${x.retained}`).join("|"));
check("hand-filled template: values", typedIn.risks[0].chance === "10" && typedIn.risks[0].values[2] === "300,000" && typedIn.risks[1].dist === "TRIANGULAR" && typedIn.risks[2].dist === "PERT" && typedIn.name === "Typed in Excel");
check("hand-filled template: another distribution by name", typedIn.risks[3].dist === "NORMAL" && typedIn.risks[3].values.join("|") === "40,000|8,000||" && riskState(typedIn.risks[3]).kind === "ok");
check("hand-filled template: a name that is not in the list is read as PERT and reported", typedIn.risks[4].dist === "PERT" && typedIn.summary.includes("1 row with a distribution name that isn" + String.fromCharCode(39) + "t in the list, read as PERT"), typedIn.summary);
check("hand-filled template: the correlation follows the IDs, not the position", typedIn.correlations[pairKey(typedIn.risks[0].id, typedIn.risks[2].id)] === "0.6" && Object.keys(typedIn.correlations).length === 1, JSON.stringify(typedIn.correlations));
check("hand-filled template runs", run(buildModel({ ...emptyProject(), risks: typedIn.risks, correlations: typedIn.correlations }).snapshot, settings).ok);

// --- 4. The results report (Excel, with charts) --------------------------------
/** Builds the report as the page does and returns its parts. */
const report = async (project: Project, title = "") => {
  const ran = run(buildModel(project).snapshot, settings);
  if (!ran.ok) throw new Error(ran.error);
  const { wb, charts } = buildResultsWorkbook(ExcelJS, project, ran, expectedByOutput(summarise(project)), new Date(2026, 11, 6));
  const bytes = await addCharts(JSZip, await wb.xlsx.writeBuffer(), "Summary", charts);
  const zip = await JSZip.loadAsync(bytes);
  const back = new ExcelJS.Workbook();
  await back.xlsx.load(bytes);
  return { ran, charts, bytes, zip, back, title };
};
const rep3 = await report(full);
const parts = Object.keys(rep3.zip.files);
check("report: sheets", rep3.back.worksheets.map((w) => w.name).join("|") === "Summary|Statistics|Risks|Chart data");
check("report: four charts when the risk is split", rep3.charts.length === 4 && [1, 2, 3, 4].every((n) => parts.includes(`xl/charts/qraChart${n}.xml`)) && parts.includes("xl/drawings/qraDrawing1.xml"));
const sheet1 = await rep3.zip.file("xl/worksheets/sheet1.xml")!.async("string"), types = await rep3.zip.file("[Content_Types].xml")!.async("string");
check("report: the Summary sheet points at the drawing, and the parts are declared", sheet1.endsWith('r:id="rIdQraDrawing"/></worksheet>') && sheet1.split("<drawing ").length === 2 && (await rep3.zip.file("xl/worksheets/_rels/sheet1.xml.rels")!.async("string")).includes("../drawings/qraDrawing1.xml") && types.split("drawingml.chart+xml").length === 5 && types.includes("/xl/drawings/qraDrawing1.xml"));
const chart1 = await rep3.zip.file("xl/charts/qraChart1.xml")!.async("string");
check("report: the S-curve has a line per output from the Chart data sheet", (chart1.match(/<c:ser>/g) ?? []).length === 3 && chart1.includes("'Chart data'!$B$5:$B$205") && chart1.includes("'Chart data'!$A$5:$A$205"));
const sumSheet = rep3.back.getWorksheet("Summary")!, dataSheet = rep3.back.getWorksheet("Chart data")!;
check("report: summary table", sumSheet.getCell("A5").value === OUTPUT_TOTAL && sumSheet.getCell("E5").value === rep3.ran.outputs[0].stats.percentiles.p80 && sumSheet.getCell("A6").value === OUTPUT_RETAINED && sumSheet.getCell("E7").value === rep3.ran.outputs[2].stats.percentiles.p80 && String(sumSheet.getCell("A1").value) === "QRA results: Road upgrade, stage 2");
check("report: chance within the allowance", sumSheet.getCell("G4").value === "Chance within allowance" && near(sumSheet.getCell("G5").value as number, rep3.ran.outputs[0].quantiles.findIndex((q) => q > 250000) / 200, 0.02), String(sumSheet.getCell("G5").value));
check("report: curve data runs from the minimum to the maximum", dataSheet.getCell("A5").value === 0 && dataSheet.getCell("A205").value === 1 && dataSheet.getCell("B5").value === rep3.ran.outputs[0].stats.min && dataSheet.getCell("B205").value === rep3.ran.outputs[0].stats.max);
let shares = 0;
for (let r = 5; r < 35; r++) shares += dataSheet.getCell(r, 8).value as number;
check("report: histogram shares add up to 100%", near(shares, 1, 1e-9), String(shares));
const risksSheet = rep3.back.getWorksheet("Risks")!;
check("report: risks with their allocation and what they took", risksSheet.getCell("A5").value === "Contaminated material found" && risksSheet.getCell("B5").value === "Retained" && risksSheet.getCell("B7").value === "Shared" && risksSheet.getCell("C7").value === 0.5 && near(risksSheet.getCell("K5").value as number, 0.3, 0.02) && typeof risksSheet.getCell("L5").value === "number");
const statSheet = rep3.back.getWorksheet("Statistics")!;
check("report: statistics include P70 and P85 for each output", statSheet.getSheetValues().some((row) => Array.isArray(row) && row[1] === "P85" && row[2] === percentile(rep3.ran.outputs[0], 85) && row[4] === percentile(rep3.ran.outputs[2], 85)));
const rep1 = await report({ ...example, risks: example.risks.map((x) => ({ ...x, allocation: "retained" as const, retained: "" })), budget: "", name: 'Tricky <name> & "quotes"' });
check("report: three charts and no allowance column when nothing is transferred", rep1.charts.length === 3 && rep1.back.getWorksheet("Summary")!.getCell("G4").value === null && rep1.back.getWorksheet("Summary")!.getCell("A6").value !== OUTPUT_RETAINED);
check("report: awkward characters in a name don't break the file", String(rep1.back.getWorksheet("Summary")!.getCell("A1").value).includes('<name> & "quotes"'));

const everyBack = await roundTrip(everyDist);
check("every distribution survives save and open", visible(everyBack.opened) === visible(everyDist), everyBack.opened.summary);
check("the file lists the distributions for the drop-down in Excel", everyBack.wb.getWorksheet("Distributions")!.getCell("A5").value === "PERT" && everyBack.wb.getWorksheet("Distributions")!.getCell("A31").value === "Discrete uniform" && everyBack.wb.getWorksheet("Distributions")!.getCell("B7").value === "Mean, Std dev" && everyBack.wb.getWorksheet("Distributions")!.getCell("C12").value === 4);

const outDir = process.argv[3];
if (outDir) {
  await writeWorkbook(ExcelJS, emptyProject()).xlsx.writeFile(`${outDir}/template.xlsx`);
  await writeWorkbook(ExcelJS, full, fullRun.ok ? resultsRows(full, fullRun, expectedByOutput(summarise(full))) : undefined).xlsx.writeFile(`${outDir}/saved.xlsx`);
  const { writeFileSync } = await import("node:fs");
  writeFileSync(`${outDir}/results.xlsx`, new Uint8Array(rep3.bytes));
  await writeWorkbook(ExcelJS, everyDist).xlsx.writeFile(`${outDir}/every-distribution.xlsx`);
  writeFileSync(`${outDir}/every-distribution-expected.csv`, everyStates.map((st, i) => [7 + i, everyDist.risks[i].dist, st.kind === "ok" ? st.mean : "", st.kind === "ok" ? st.mean * st.share : ""].join(",")).join(String.fromCharCode(10)));
  writeFileSync(`${outDir}/results-retained-only.xlsx`, new Uint8Array(rep1.bytes));
  console.log(`     wrote template.xlsx, saved.xlsx, results.xlsx and results-retained-only.xlsx to ${outDir}`);
}

const xlsx = process.argv[2];
if (xlsx && xlsx !== "-") {
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.readFile(xlsx);
  const found = readWorkbook(wb);
  console.log(`     ${found.summary}`);
  check("QRA template: only the Risk Register is read", found.summary === "3 risk events from Risk Register", found.summary);
  check("QRA template: probability 0.3 becomes 30%", found.risks[0]?.name === "Contaminated material found" && found.risks[0]?.chance === "30" && found.risks[0]?.values[1] === "90,000", JSON.stringify(found.risks[0]));
  const imported = run(buildModel({ ...emptyProject(), risks: found.risks }).snapshot, settings);
  const same = run(buildModel({ ...emptyProject(), risks: example.risks.slice(0, 3) }).snapshot, settings);
  check("QRA template gives the same P80 as the same three risks typed in", imported.ok && same.ok && imported.outputs[0].stats.percentiles.p80 === same.outputs[0].stats.percentiles.p80);
}

console.log(failed ? `\n${failed} check(s) failed` : "\nAll checks passed");
process.exit(failed ? 1 : 0);
