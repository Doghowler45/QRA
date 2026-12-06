/**
 * The Monte Carlo simulation engine. It works on a spreadsheet model: a snapshot of
 * cells holding formulas, with SIM.<distribution>(...) for uncertain inputs and
 * SIM.OUTPUT(...) for the results to track.
 *
 * 1. Load the workbook snapshot (formulas + Excel's values) into a flat cell array.
 * 2. Compile every formula; keep only those that feed a SIM.OUTPUT cell.
 * 3. Base case: evaluate with every distribution at its mean (what the SIM.
 *    cell functions show in Excel) and compare with Excel's values. Any
 *    difference stops the run: results are never silently wrong.
 * 4. For each simulation (one per SIM.SCENARIO value): draw Latin Hypercube or
 *    Monte Carlo samples (the same draws in every simulation), correlate them,
 *    and run the iterations, in batches when auto-stop is on.
 * 5. Summarise each output: statistics, histogram, percentiles, sensitivity.
 */
import { compileFormula, cellKey, colName, num, type Fn, type OutputSpec, type SimContext } from "./formula";
import { cholesky, imanConover, nearestCorrelation, spearman } from "./correlation";
import type {
  CorrelationInfo,
  InputSampleStats,
  ModelSnapshot,
  OutputResult,
  RunFailure,
  RunResult,
  RunSettings,
  ScenarioDriver,
  SimulationResult,
} from "../shared/risk";
import { MAX_ITERATIONS } from "../shared/risk";

interface Cell {
  key: string;
  display: string;
}

type Site = SimContext["sites"][number];

const PERCENTILES = [1, 5, 10, 25, 50, 75, 80, 90, 95, 99];
const HISTOGRAM_BINS = 30;
const BATCH = 1000;

// ---------------------------------------------------------------------------
// Random numbers
// ---------------------------------------------------------------------------
/** Small, fast, seedable PRNG (mulberry32): the same seed gives the same run on any machine. */
function prng(seed: number) {
  let s = seed >>> 0;
  return () => {
    s = (s + 0x6d2b79f5) | 0;
    let t = Math.imul(s ^ (s >>> 15), 1 | s);
    t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t;
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
  };
}

/** Uniform draws per input: u[input][iteration], strictly inside (0, 1). */
function draws(inputs: number, n: number, seed: number, lhs: boolean): Float64Array[] {
  const rand = prng(seed);
  const eps = 1e-12;
  return Array.from({ length: inputs }, () => {
    const out = new Float64Array(n);
    if (lhs) {
      // Latin Hypercube: one draw from each of n equal-probability strata, in random order.
      const perm = new Int32Array(n);
      for (let i = 0; i < n; i++) perm[i] = i;
      for (let i = n - 1; i > 0; i--) {
        const j = Math.floor(rand() * (i + 1));
        const t = perm[i];
        perm[i] = perm[j];
        perm[j] = t;
      }
      for (let i = 0; i < n; i++) out[i] = Math.min(1 - eps, Math.max(eps, (perm[i] + rand()) / n));
    } else {
      for (let i = 0; i < n; i++) out[i] = Math.min(1 - eps, Math.max(eps, rand()));
    }
    return out;
  });
}

// ---------------------------------------------------------------------------
// Statistics
// ---------------------------------------------------------------------------
function ranks(xs: ArrayLike<number>): Float64Array {
  const idx = Array.from({ length: xs.length }, (_, i) => i).sort((a, b) => xs[a] - xs[b]);
  const r = new Float64Array(xs.length);
  for (let i = 0; i < idx.length; ) {
    let j = i;
    while (j + 1 < idx.length && xs[idx[j + 1]] === xs[idx[i]]) j++;
    const avg = (i + j) / 2 + 1; // ties share the average rank
    for (let k = i; k <= j; k++) r[idx[k]] = avg;
    i = j + 1;
  }
  return r;
}

function pearson(a: Float64Array, b: Float64Array): number {
  const n = a.length;
  let ma = 0, mb = 0;
  for (let i = 0; i < n; i++) {
    ma += a[i];
    mb += b[i];
  }
  ma /= n;
  mb /= n;
  let sab = 0, saa = 0, sbb = 0;
  for (let i = 0; i < n; i++) {
    const da = a[i] - ma, db = b[i] - mb;
    sab += da * db;
    saa += da * da;
    sbb += db * db;
  }
  return saa && sbb ? sab / Math.sqrt(saa * sbb) : 0;
}

/** Percentile of sorted data with linear interpolation (Excel's PERCENTILE.INC). */
function percentileSorted(s: Float64Array, q: number): number {
  if (!s.length) return NaN;
  const pos = q * (s.length - 1);
  const lo = Math.floor(pos), hi = Math.ceil(pos);
  return s[lo] + (s[hi] - s[lo]) * (pos - lo);
}

function basicStats(values: Float64Array) {
  const sorted = Float64Array.from(values.filter(Number.isFinite)).sort();
  const n = sorted.length;
  const mean = n ? sorted.reduce((a, b) => a + b, 0) / n : NaN;
  const sd = n > 1 ? Math.sqrt(sorted.reduce((a, b) => a + (b - mean) ** 2, 0) / (n - 1)) : 0;
  return { sorted, n, mean, sd };
}

interface InputSeries {
  name: string;
  cell: string;
  /** Uniform draws (rank information). */
  u: Float64Array;
  /** Sampled values (NaN when the input wasn't evaluated in that iteration). */
  x: Float64Array;
}

function summarise(values: Float64Array, inputs: InputSeries[], spec: { cell: string; name: string; group?: string }): OutputResult {
  const okIdx: number[] = [];
  values.forEach((x, i) => Number.isFinite(x) && okIdx.push(i));
  const { sorted, n, mean, sd } = basicStats(values);
  const min = n ? sorted[0] : NaN, max = n ? sorted[n - 1] : NaN;

  const counts = new Array<number>(HISTOGRAM_BINS).fill(0);
  const width = (max - min) / HISTOGRAM_BINS;
  for (const x of sorted) counts[width > 0 ? Math.min(HISTOGRAM_BINS - 1, Math.floor((x - min) / width)) : 0]++;

  // Sensitivity: Spearman rank correlation between each input's draws and this output.
  const okVals = Float64Array.from(okIdx, (i) => values[i]);
  const outRanks = ranks(okVals);
  const correlations = inputs
    .map((inp) => ({ name: inp.name, cell: inp.cell, correlation: pearson(ranks(Float64Array.from(okIdx, (i) => inp.u[i])), outRanks) }))
    .filter((s) => Number.isFinite(s.correlation))
    .sort((a, b) => Math.abs(b.correlation) - Math.abs(a.correlation));
  // Contribution to variance: each input's squared rank correlation as a share of the total.
  const sumSq = correlations.reduce((t, s) => t + s.correlation ** 2, 0);
  const sensitivity = correlations.map((s) => ({ ...s, share: sumSq > 0 ? s.correlation ** 2 / sumSq : 0 }));

  // Shape and tails. Skewness and kurtosis follow Excel's SKEW and KURT, so the results sheet's formulas agree.
  let m3 = 0, m4 = 0, negatives = 0, lowSum = 0, lowN = 0, highSum = 0, highN = 0;
  const p10v = percentileSorted(sorted, 0.1), p90v = percentileSorted(sorted, 0.9);
  for (const x of sorted) {
    const d = x - mean;
    m3 += d ** 3;
    m4 += d ** 4;
    if (x < 0) negatives++;
    if (x <= p10v) { lowSum += x; lowN++; }
    if (x >= p90v) { highSum += x; highN++; }
  }
  const skewness = n > 2 && sd > 0 ? (n / ((n - 1) * (n - 2))) * (m3 / sd ** 3) : 0;
  const kurtosis = n > 3 && sd > 0 ? ((n * (n + 1)) / ((n - 1) * (n - 2) * (n - 3))) * (m4 / sd ** 4) - (3 * (n - 1) ** 2) / ((n - 2) * (n - 3)) : 0;
  const top = sensitivity.slice(0, 8).map((s) => inputs.find((i) => i.cell === s.cell && i.name === s.name)!);

  // Mean output in each decile of each top input (draws are uniform, so the decile is floor(10u)).
  const byDecile = top.map((inp) => {
    const sum = new Array<number>(10).fill(0), cnt = new Array<number>(10).fill(0);
    for (const i of okIdx) {
      const d = Math.min(9, Math.floor(inp.u[i] * 10));
      sum[d] += values[i];
      cnt[d]++;
    }
    return { name: inp.name, cell: inp.cell, means: sum.map((s, d) => (cnt[d] ? s / cnt[d] : NaN)) };
  });

  // Scenario analysis: inputs whose draws are unusually high / low in the output's top and bottom 10%.
  const p10 = percentileSorted(sorted, 0.1), p90 = percentileSorted(sorted, 0.9);
  const drivers = (subset: number[]): ScenarioDriver[] => {
    if (subset.length < 20) return [];
    const se = Math.sqrt(1 / 12) / Math.sqrt(subset.length);
    return inputs
      .map((inp) => {
        const m = subset.reduce((s, i) => s + inp.u[i], 0) / subset.length;
        return { name: inp.name, cell: inp.cell, avgPercentile: m * 100, z: (m - 0.5) / se };
      })
      .filter((d) => Math.abs(d.z) >= 3)
      .sort((a, b) => Math.abs(b.z) - Math.abs(a.z))
      .slice(0, 5);
  };

  // Scatter points for the top three drivers.
  const scatter = top.slice(0, 3).map((inp) => {
    const points: [number, number][] = [];
    for (const i of okIdx) {
      if (Number.isFinite(inp.x[i])) points.push([inp.x[i], values[i]]);
      if (points.length >= 300) break;
    }
    return { name: inp.name, cell: inp.cell, points };
  });

  return {
    cell: spec.cell,
    name: spec.name,
    group: spec.group,
    errors: values.length - n,
    stats: {
      n,
      mean,
      meanCI: n > 1 ? (1.96 * sd) / Math.sqrt(n) : NaN,
      sd,
      min,
      max,
      percentiles: Object.fromEntries(PERCENTILES.map((p) => [`p${p}`, percentileSorted(sorted, p / 100)])),
      skewness,
      kurtosis,
      lowTailMean: lowN ? lowSum / lowN : NaN,
      highTailMean: highN ? highSum / highN : NaN,
      probNegative: n ? negatives / n : 0,
    },
    histogram: { from: min, to: max, counts },
    quantiles: Array.from({ length: 201 }, (_, i) => percentileSorted(sorted, i / 200)),
    sensitivity,
    byDecile,
    scenarios: {
      top: drivers(okIdx.filter((i) => values[i] >= p90)),
      bottom: drivers(okIdx.filter((i) => values[i] <= p10)),
    },
    scatter,
  };
}

// ---------------------------------------------------------------------------
// Model building and the base-case check
// ---------------------------------------------------------------------------
const sameValue = (excel: unknown, engine: unknown): boolean => {
  const excelErr = typeof excel === "string" && excel.startsWith("#");
  const engineErr = (typeof engine === "number" && !Number.isFinite(engine)) || engine instanceof Error;
  if (excelErr || engineErr) return excelErr && engineErr;
  if (typeof excel === "number" || typeof excel === "boolean") {
    const a = num(excel), b = num(engine);
    return Math.abs(a - b) <= 1e-9 * Math.max(1, Math.abs(a), Math.abs(b));
  }
  return String(excel ?? "") === String(engine ?? "");
};

const describe = (v: unknown) => (typeof v === "number" ? (Number.isFinite(v) ? String(Number(v.toPrecision(10))) : "an error") : JSON.stringify(v));

export function simulate(snapshot: ModelSnapshot, settings: RunSettings): RunResult | RunFailure {
  const started = performance.now();

  // 1. Cells: constants and formulas from every sheet's used range.
  const index = new Map<string, number>();
  const cells: Cell[] = [];
  const values: unknown[] = [];
  const slot = (key: string) => {
    let i = index.get(key);
    if (i === undefined) {
      i = cells.length;
      index.set(key, i);
      cells.push({ key, display: key });
      values.push(null);
    }
    return i;
  };
  const formulas: { slot: number; sheet: string; text: string; excel: unknown }[] = [];
  for (const sh of snapshot.sheets) {
    sh.formulas.forEach((row, r) =>
      row.forEach((f, c) => {
        const excel = sh.values[r]?.[c];
        if (f === "" && (excel === "" || excel == null)) return;
        const col = sh.col0 + c + 1, rowNo = sh.row0 + r + 1;
        const s = slot(cellKey(sh.name, col, rowNo));
        cells[s].display = `${/^[A-Za-z_][\w.]*$/.test(sh.name) ? sh.name : `'${sh.name.replace(/'/g, "''")}'`}!${colName(col)}${rowNo}`;
        if (typeof f === "string" && f.startsWith("=")) formulas.push({ slot: s, sheet: sh.name, text: f, excel });
        // Formula cells start with Excel's value too: cells outside the outputs' formulas
        // (e.g. a correlation matrix's labels) are read from it; the rest are recalculated.
        values[s] = excel === "" ? null : excel;
      }),
    );
  }

  // 2. Compile.
  const ctx: SimContext = { sampling: false, u: new Float64Array(0), sites: [], correlations: [], scenario: 0, scenarios: [] };
  const compiled = new Map<number, { fn: Fn; deps: Set<number> }>();
  const failed = new Map<number, string>();
  const outputs: (OutputSpec & { slot: number })[] = [];
  for (const f of formulas) {
    const before = [ctx.sites.length, ctx.correlations.length, ctx.scenarios.length];
    try {
      const r = compileFormula({ slot }, ctx, f.sheet, cells[f.slot].key, cells[f.slot].display, f.text);
      compiled.set(f.slot, { fn: r.fn, deps: r.deps });
      if (r.output) outputs.push({ slot: f.slot, ...r.output });
    } catch (err) {
      ctx.sites.length = before[0];
      ctx.correlations.length = before[1];
      ctx.scenarios.length = before[2];
      failed.set(f.slot, (err as Error).message);
    }
  }
  const outputFailures = [...failed].filter(([, why]) => why.startsWith("SIM."));
  if (outputFailures.length) {
    return { ok: false, error: "Some SIM functions are used incorrectly.", details: outputFailures.slice(0, 10).map(([s, why]) => `${cells[s].display}: ${why}`) };
  }
  if (!outputs.length) {
    return { ok: false, error: "No outputs yet. Select a result cell and choose Mark as output, or wrap its formula in SIM.OUTPUT()." };
  }

  // Only formulas that feed an output are evaluated.
  const cone = new Set<number>();
  const stack = outputs.map((o) => o.slot);
  const blockers: string[] = [];
  while (stack.length) {
    const s = stack.pop()!;
    if (cone.has(s)) continue;
    cone.add(s);
    if (failed.has(s)) blockers.push(`${cells[s].display}: ${failed.get(s)}`);
    for (const d of compiled.get(s)?.deps ?? []) if (compiled.has(d) || failed.has(d)) stack.push(d);
  }
  if (blockers.length) {
    return { ok: false, error: "The engine can't calculate some formulas that feed your outputs.", details: blockers.slice(0, 10) };
  }

  // Topological order over the cone (Kahn); a leftover means a circular reference.
  const indeg = new Map<number, number>(), users = new Map<number, number[]>();
  for (const s of cone) indeg.set(s, 0);
  for (const s of cone) {
    for (const d of compiled.get(s)!.deps) {
      if (!cone.has(d)) continue;
      indeg.set(s, indeg.get(s)! + 1);
      (users.get(d) ?? users.set(d, []).get(d)!).push(s);
    }
  }
  const queue = [...cone].filter((s) => indeg.get(s) === 0);
  const order: { slot: number; fn: Fn }[] = [];
  for (let qi = 0; qi < queue.length; qi++) {
    const s = queue[qi];
    order.push({ slot: s, fn: compiled.get(s)!.fn });
    for (const u of users.get(s) ?? []) {
      indeg.set(u, indeg.get(u)! - 1);
      if (indeg.get(u) === 0) queue.push(u);
    }
  }
  if (order.length !== cone.size) {
    return { ok: false, error: "Your outputs depend on a circular reference, which can't be simulated yet." };
  }

  // Inputs that actually feed an output.
  const coneCells = new Set([...cone].map((s) => cells[s].display));
  const sites = ctx.sites.filter((s) => coneCells.has(s.cell));
  if (!sites.length) {
    return { ok: false, error: "No uncertain inputs feed your outputs. Add an input (e.g. =SIM.PERT(80, 100, 140)) to a cell your outputs depend on." };
  }

  // 3. Base case vs Excel (simulation 1, every input at its mean).
  const v = values.slice();
  ctx.sampling = false;
  ctx.scenario = 0;
  for (const { slot: s, fn } of order) v[s] = fn(v);
  const excelBySlot = new Map(formulas.map((f) => [f.slot, f.excel]));
  const mismatches: string[] = [];
  for (const { slot: s } of order) {
    if (!sameValue(excelBySlot.get(s), v[s])) mismatches.push(`${cells[s].display}: Excel shows ${describe(excelBySlot.get(s))}, the engine calculates ${describe(v[s])}`);
  }
  // Names and groups given as cell references (e.g. the description column of a cost table).
  const textFrom = (fn: Fn | undefined) => {
    const x = fn?.(v);
    return typeof x === "string" && x.trim() ? x.trim() : typeof x === "number" && Number.isFinite(x) ? String(x) : null;
  };
  for (const s of ctx.sites) s.name = textFrom(s.nameFn) ?? s.name;
  for (const o of outputs) {
    o.name = textFrom(o.nameFn) ?? o.name;
    o.group = textFrom(o.groupFn) ?? o.group;
  }
  for (const sc of ctx.scenarios) sc.name = textFrom(sc.nameFn) ?? sc.name;

  if (mismatches.length) {
    return {
      ok: false,
      error: `The engine's results don't match Excel for ${mismatches.length} cell${mismatches.length === 1 ? "" : "s"}, so the run was stopped. Make sure Excel has finished calculating and try again.`,
      details: mismatches.slice(0, 10),
    };
  }

  // Multiple simulations: SIM.SCENARIO cells that feed an output must agree on how many.
  const scenarioCells = ctx.scenarios.filter((s) => coneCells.has(s.cell));
  const counts = scenarioCells.map((s) => s.values(v).length);
  const simCount = counts.length ? Math.max(...counts) : 1;
  if (counts.some((c) => c !== simCount)) {
    return { ok: false, error: "Every SIM.SCENARIO needs the same number of values (one per simulation).", details: scenarioCells.map((s, i) => `${s.cell}: ${counts[i]} values`) };
  }
  if (simCount > 20) return { ok: false, error: "Up to 20 simulations can be run at once (SIM.SCENARIO has more values)." };

  // Correlation matrices: validated once, applied to every batch.
  const corr = prepareCorrelations(ctx, v, sites);
  if (!corr.ok) return corr.failure;

  const warnings: string[] = [...corr.warnings];
  const idle = ctx.sites.filter((s) => !coneCells.has(s.cell)).length;
  if (idle) warnings.push(`${idle} input${idle === 1 ? " doesn't" : "s don't"} feed any output, so ${idle === 1 ? "it was" : "they were"} left out of the run.`);
  if (failed.size) {
    warnings.push(
      failed.size === 1
        ? "1 formula the engine can't calculate doesn't feed any output, so it was skipped."
        : `${failed.size} formulas the engine can't calculate don't feed any output, so they were skipped.`,
    );
  }

  // 4. Run each simulation.
  const autoStop = !!settings.autoStop;
  const maxN = Math.min(MAX_ITERATIONS, Math.max(1, Math.floor(settings.iterations)));
  const lhs = settings.sampling === "lhs";
  const outSlots = outputs.map((o) => o.slot);
  const simulations: SimulationResult[] = [];
  const stored: { columns: string[]; data: Float64Array[] }[] = [];
  let converged = !autoStop;
  let firstN = 0;
  let correlationInfo: CorrelationInfo[] = [];
  const inputSamples = new Map<Site, InputSampleStats>();

  for (let sim = 0; sim < simCount; sim++) {
    ctx.scenario = sim;
    const outVals = outputs.map(() => new Float64Array(maxN));
    const inVals = sites.map(() => new Float64Array(maxN));
    const uAll = ctx.sites.map(() => new Float64Array(maxN));
    let n = 0, prevP90: number[] | null = null, simConverged = !autoStop;

    for (let batch = 0; n < maxN; batch++) {
      const size = autoStop ? Math.min(BATCH, maxN - n) : maxN;
      // The same seeds in every simulation, so they differ only by their scenario values.
      const u = draws(ctx.sites.length, size, settings.seed + batch * 1009, lhs);
      corr.apply(u, prng(((settings.seed ^ 0x9e3779b9) + batch * 7919) >>> 0));
      ctx.u = new Float64Array(ctx.sites.length);
      ctx.sampling = true;
      for (let it = 0; it < size; it++) {
        for (let k = 0; k < u.length; k++) ctx.u[k] = u[k][it];
        for (let k = 0; k < sites.length; k++) sites[k].value = NaN;
        for (let j = 0; j < order.length; j++) v[order[j].slot] = order[j].fn(v);
        for (let k = 0; k < outSlots.length; k++) {
          const x = v[outSlots[k]];
          outVals[k][n + it] = typeof x === "number" || typeof x === "boolean" ? num(x) : NaN;
        }
        for (let k = 0; k < sites.length; k++) inVals[k][n + it] = sites[k].value;
      }
      for (let k = 0; k < u.length; k++) uAll[k].set(u[k], n);
      ctx.sampling = false;
      n += size;
      if (!autoStop) break;

      // Convergence: each output's mean known to within max(0.5% of the mean, 2% of the sd),
      // and its P90 moving less than that since the last batch.
      if (n >= 2 * BATCH) {
        const now = outVals.map((col) => basicStats(col.subarray(0, n)));
        const p90 = now.map((s) => percentileSorted(s.sorted, 0.9));
        simConverged = now.every((s, k) => {
          const tol = Math.max(0.005 * Math.abs(s.mean), 0.02 * s.sd, 1e-12);
          const ci = (1.96 * s.sd) / Math.sqrt(Math.max(1, s.n));
          return !s.n || (ci <= tol && prevP90 !== null && Math.abs(p90[k] - prevP90[k]) <= tol);
        });
        prevP90 = p90;
        if (simConverged) break;
      }
    }
    if (sim === 0) {
      firstN = n;
      converged = simConverged;
      correlationInfo = corr.measure(uAll.map((col) => col.subarray(0, n)));
    }
    if (!simConverged) converged = false;

    // 5. Summaries. Only inputs that were actually evaluated count (blank template rows are skipped).
    const used = sites.map((s, k) => ({ s, k })).filter(({ s }) => s.used);
    const series: InputSeries[] = used.map(({ s, k }) => ({ name: s.name, cell: s.cell, u: uAll[s.k].subarray(0, n), x: inVals[k].subarray(0, n) }));
    const results = outputs.map((o, k) => summarise(outVals[k].subarray(0, n), series, { cell: cells[o.slot].display, name: o.name, group: o.group }));
    if (sim === 0) {
      results.forEach((r) => r.errors && warnings.push(`${r.name}: ${r.errors} of ${n} iterations produced an error and were left out.`));
      // What each input actually took, as a check that it was sampled as intended.
      for (const { s, k } of used) {
        const st = basicStats(inVals[k].subarray(0, n));
        if (!st.n) continue;
        let hits = 0;
        for (const x of st.sorted) if (x !== 0) hits++;
        inputSamples.set(s, {
          mean: st.mean,
          sd: st.sd,
          min: st.sorted[0],
          max: st.sorted[st.n - 1],
          p10: percentileSorted(st.sorted, 0.1),
          p50: percentileSorted(st.sorted, 0.5),
          p90: percentileSorted(st.sorted, 0.9),
          occurred: s.event ? hits / st.n : undefined,
        });
      }
    }
    simulations.push({
      name: `Simulation ${sim + 1}`,
      scenarioValues: scenarioCells.map((s) => ({ cell: s.cell, name: s.name, value: s.values(v).at(sim) ?? NaN })),
      outputs: results,
    });
    stored.push({
      columns: [...used.map(({ s }) => `${s.name} (input)`), ...outputs.map((o) => `${o.name} (output)`)],
      data: [...used.map(({ k }) => inVals[k].subarray(0, n)), ...outVals.map((c) => c.subarray(0, n))],
    });
  }
  ctx.scenario = 0;
  if (autoStop && !converged) warnings.push(`Results hadn't fully stabilised after ${maxN.toLocaleString("en-US")} iterations; consider a higher maximum.`);

  // Keep the iterations so they can be exported.
  // Web Crypto, so the engine also runs in a browser (the QRA web app). randomUUID needs a
  // secure context there; the id only has to be unique among the few runs kept in memory.
  const runId = globalThis.crypto?.randomUUID?.() ?? `run-${Date.now().toString(36)}-${Math.random().toString(36).slice(2)}`;
  rememberRun(runId, stored);
  const usedSites = sites.filter((s) => s.used);

  return {
    ok: true,
    runId,
    settings: { ...settings, iterations: firstN },
    seconds: (performance.now() - started) / 1000,
    formulasEvaluated: order.length,
    inputs: usedSites.map((s) => ({ cell: s.cell, name: s.name, dist: s.dist, params: s.params, event: s.event || undefined, sampled: inputSamples.get(s) })),
    outputs: simulations[0].outputs,
    simulations: simCount > 1 ? simulations : [],
    convergence: { autoStop, converged, iterations: firstN },
    correlations: correlationInfo,
    warnings,
  };
}

// ---------------------------------------------------------------------------
// Correlation matrices (=SIM.CORRELATION)
// ---------------------------------------------------------------------------
interface CorrelationPlan {
  cell: string;
  inputs: string[];
  chosen: Site[];
  target: number[][];
  used: number[][];
  adjusted: boolean;
}

function prepareCorrelations(
  ctx: SimContext,
  v: unknown[],
  sites: Site[],
):
  | {
      ok: true;
      warnings: string[];
      apply: (u: Float64Array[], rand: () => number) => void;
      measure: (u: Float64Array[]) => CorrelationInfo[];
    }
  | { ok: false; failure: RunFailure } {
  const plans: CorrelationPlan[] = [];
  const warnings: string[] = [];
  const fail = (error: string, details?: string[]) => ({ ok: false as const, failure: { ok: false as const, error, details } });
  const claimed = new Map<Site, string>();
  const byName = new Map<string, Site[]>();
  for (const s of sites) (byName.get(s.name.toLowerCase()) ?? byName.set(s.name.toLowerCase(), []).get(s.name.toLowerCase())!).push(s);

  for (const m of ctx.correlations) {
    if (m.rows !== m.cols || m.rows < 3) {
      return fail(`The correlation matrix in ${m.cell} must be square, with input names in its first row and first column.`);
    }
    const k = m.rows - 1;
    const at = (r: number, c: number) => v[m.slots[r * m.cols + c]];
    const label = (x: unknown) => (x == null ? "" : String(x).trim());
    const top = Array.from({ length: k }, (_, j) => label(at(0, j + 1)));
    const left = Array.from({ length: k }, (_, i) => label(at(i + 1, 0)));
    if (top.some((t, i) => t.toLowerCase() !== left[i].toLowerCase())) {
      return fail(`The correlation matrix in ${m.cell} needs the same input names, in the same order, across its first row and down its first column.`);
    }

    const chosen: Site[] = [];
    for (const name of top) {
      const found = byName.get(name.toLowerCase()) ?? [];
      if (found.length !== 1) {
        return fail(
          found.length
            ? `"${name}" in the correlation matrix (${m.cell}) matches ${found.length} inputs; give them different names.`
            : `"${name}" in the correlation matrix (${m.cell}) doesn't match the name of any input that feeds an output.`,
        );
      }
      if (claimed.has(found[0])) return fail(`"${name}" is in two correlation matrices (${claimed.get(found[0])} and ${m.cell}). An input can only be in one.`);
      claimed.set(found[0], m.cell);
      chosen.push(found[0]);
    }

    // Coefficients: either triangle may be filled in; a blank diagonal counts as 1.
    const coef = (r: number, c: number): number | null => {
      const x = at(r + 1, c + 1);
      return x == null || x === "" ? null : num(x);
    };
    const target = Array.from({ length: k }, () => new Array<number>(k).fill(0));
    for (let i = 0; i < k; i++) {
      for (let j = 0; j < k; j++) {
        const a = coef(i, j), b = coef(j, i);
        if (i === j) {
          if (a !== null && Math.abs(a - 1) > 1e-9) return fail(`The diagonal of the correlation matrix in ${m.cell} must be 1 ("${top[i]}" has ${a}).`);
          target[i][j] = 1;
          continue;
        }
        if (a !== null && b !== null && Math.abs(a - b) > 1e-9) {
          return fail(`The correlation matrix in ${m.cell} isn't symmetric: "${top[i]}" and "${top[j]}" have ${a} and ${b}.`);
        }
        const x = a ?? b ?? 0;
        if (!Number.isFinite(x) || x < -1 || x > 1) return fail(`Correlations must be between -1 and 1; "${top[i]}" / "${top[j]}" in ${m.cell} has ${x}.`);
        target[i][j] = x;
      }
    }

    // Inconsistent coefficients (not positive definite): use the nearest valid matrix.
    let used = target, adjusted = false;
    if (!cholesky(target)) {
      used = nearestCorrelation(target);
      adjusted = true;
      warnings.push(`The correlations in ${m.cell} weren't consistent with each other, so the nearest valid set was used.`);
    }
    plans.push({ cell: m.cell, inputs: top, chosen, target, used, adjusted });
  }

  return {
    ok: true,
    warnings,
    apply: (u, rand) => plans.forEach((p) => imanConover(p.chosen.map((s) => u[s.k]), p.used, rand)),
    // How close the achieved rank correlations came to the target.
    measure: (u) =>
      plans.map((p) => {
        let maxDifference = 0;
        for (let i = 0; i < p.chosen.length; i++) {
          for (let j = i + 1; j < p.chosen.length; j++) {
            maxDifference = Math.max(maxDifference, Math.abs(spearman(u[p.chosen[i].k], u[p.chosen[j].k]) - p.target[i][j]));
          }
        }
        return { cell: p.cell, inputs: p.inputs, adjusted: p.adjusted, maxDifference };
      }),
  };
}

// ---------------------------------------------------------------------------
// Recent runs, kept in memory for exporting iterations
// ---------------------------------------------------------------------------
type StoredSim = { columns: string[]; data: Float64Array[] };
const runs = new Map<string, StoredSim[]>();

function rememberRun(id: string, sims: StoredSim[]) {
  runs.set(id, sims);
  while (runs.size > 3) runs.delete(runs.keys().next().value!);
}

/** Iterations offset..offset+limit of one simulation of a recent run (errors and skipped values as null). */
export function getIterations(id: string, offset: number, limit: number, sim = 0) {
  const run = runs.get(id)?.[sim];
  if (!run) return null;
  const total = run.data[0]?.length ?? 0;
  const end = Math.min(total, offset + limit);
  const rows: (number | null)[][] = [];
  for (let i = offset; i < end; i++) rows.push(run.data.map((col) => (Number.isFinite(col[i]) ? col[i] : null)));
  return { total, columns: run.columns, rows };
}
