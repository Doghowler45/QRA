/**
 * The QRA web app's data: a risk register (events with a chance and an impact
 * range). Nothing here needs Excel.
 *
 * The simulation engine works on a spreadsheet model: cells holding formulas such
 * as =SIM.EVENT(...) and =SIM.OUTPUT(...). To run a simulation the register is laid
 * out as a small workbook snapshot in that form and handed to the engine.
 */
import { DISTRIBUTIONS, DIST_GROUPS, DIST_ORDER, isDistId, isScalar, type DistGroup, type DistId } from "../shared/distributions";
import type { ModelSnapshot, SheetSnapshot } from "../shared/risk";

/**
 * The distributions an impact can follow: every one whose values are single
 * numbers. (SIM.EVENT is left out because the register adds the chance itself;
 * the three that take lists of values need a range of cells.)
 */
export const IMPACT_DISTS: DistId[] = DIST_ORDER.filter((d) => isScalar(d) && d !== "EVENT");
/** The same list in groups, for a picker: the common ones first. */
export const IMPACT_GROUPS: [DistGroup, DistId[]][] = DIST_GROUPS.map((g): [DistGroup, DistId[]] => [g, IMPACT_DISTS.filter((d) => DISTRIBUTIONS[d].group === g)]).filter(([, list]) => list.length > 0);
/** The most values any impact distribution takes (Beta (general): alpha, beta, min, max). */
export const MAX_VALUES = Math.max(...IMPACT_DISTS.map((d) => DISTRIBUTIONS[d].params.length));
/** PERT and Triangular: min, most likely, max. They can be a fixed impact (all three the same). */
export const isThreePoint = (d: DistId) => d === "PERT" || d === "TRIANGULAR";
/** What each value of a distribution is called, e.g. ["Mean", "Std dev"]. */
export const valueLabels = (d: DistId) => DISTRIBUTIONS[d].params.map((p) => p.label);

/** Numbers are kept as typed (e.g. "1,200,000") and read with parseAmount. */
export interface RiskEvent {
  id: string;
  name: string;
  notes: string;
  /** Chance it happens, as a percentage (e.g. "30"). */
  chance: string;
  /** The distribution of the impact if it happens. */
  dist: DistId;
  /** That distribution's values in order, e.g. min, most likely, max for PERT. Always MAX_VALUES long; unused ones are "". */
  values: string[];
  /** Who carries the risk: the agency (retained), the private partner (transferred), or both (shared). */
  allocation: Allocation;
  /** For a shared risk: the share the agency keeps, as a percentage as typed (e.g. "40"). */
  retained: string;
}

export type Allocation = "retained" | "transferred" | "shared";
export const ALLOCATIONS: [Allocation, string][] = [["retained", "Retained"], ["transferred", "Transferred"], ["shared", "Shared"]];

/** The fraction of a risk the agency keeps: 1 retained, 0 transferred. NaN for a shared risk without a valid percentage. */
export function retainedShare(row: Pick<RiskEvent, "allocation" | "retained">): number {
  if (row.allocation === "retained") return 1;
  if (row.allocation === "transferred") return 0;
  const x = parseAmount(row.retained);
  return x === null || Number.isNaN(x) || x < 0 || x > 100 ? NaN : x / 100;
}

/**
 * Rank correlations between pairs of risks, as typed (-1 to 1), keyed by pairKey.
 * A pair that isn't there is independent (0).
 */
export type Correlations = Record<string, string>;

/** The key of a pair of risks in Correlations: the same whichever way round they're given. */
export const pairKey = (a: string, b: string) => (a < b ? `${a}|${b}` : `${b}|${a}`);

export interface Project {
  version: 1;
  name: string;
  risks: RiskEvent[];
  correlations: Correlations;
  /** Contingency allowance for the allowance check, as typed; blank means the expected value. */
  budget: string;
}

export const OUTPUT_TOTAL = "Total risk cost";
/** The part of the total the agency keeps, and the part passed to the private partner. */
export const OUTPUT_RETAINED = "Retained risk";
export const OUTPUT_TRANSFERRED = "Transferred risk";

let counter = 0;
export const newId = () => `${Date.now().toString(36)}-${(counter++).toString(36)}-${Math.random().toString(36).slice(2, 7)}`;

const noValues = () => Array.from({ length: MAX_VALUES }, () => "");
/** A list of values padded or cut to MAX_VALUES. */
export const padValues = (values: string[]) => [...values, ...noValues()].slice(0, MAX_VALUES);

export const blankRisk = (): RiskEvent => ({ id: newId(), name: "", notes: "", chance: "", dist: "PERT", values: noValues(), allocation: "retained", retained: "" });

export const emptyProject = (): Project => ({ version: 1, name: "", risks: [blankRisk(), blankRisk(), blankRisk()], correlations: {}, budget: "" });

/** A short register that shows how the table is filled in (the first three rows are the QRA template's examples). */
export function exampleProject(): Project {
  // The last number is the share the agency keeps (%): 100 is retained, 0 is transferred, between is shared.
  const risks: [string, string, number, number, number, number, number][] = [
    ["Contaminated material found", "Historic fill on site; disposal costs", 30, 50000, 90000, 180000, 100],
    ["Wet weather delays", "Extended preliminaries in winter", 40, 20000, 45000, 100000, 0],
    ["Utility conflict requires redesign", "Unrecorded services", 20, 30000, 60000, 120000, 50],
    ["Rock in excavation", "Harder ground than the survey shows", 25, 40000, 110000, 260000, 0],
    ["Late design change by the client", "Scope change after tender", 15, 25000, 70000, 200000, 100],
    ["Subcontractor insolvency", "Re-tender and delay", 5, 80000, 150000, 400000, 0],
  ];
  return {
    version: 1,
    name: "Example: road upgrade",
    risks: risks.map(([name, notes, p, a, m, b, keep]) => ({ ...blankRisk(), name, notes, chance: String(p), values: padValues([a, m, b].map((x) => tidyAmount(String(x)))), allocation: keep === 100 ? "retained" : keep === 0 ? "transferred" : "shared", retained: keep > 0 && keep < 100 ? String(keep) : "" })),
    correlations: {},
    budget: "",
  };
}

// ---------------------------------------------------------------------------
// Reading what was typed
// ---------------------------------------------------------------------------
/** A typed amount: commas, spaces and a currency symbol are ignored. null when blank, NaN when not a number. */
export function parseAmount(text: string): number | null {
  const t = text.replace(/[\s,$£€%]/g, "");
  if (t === "") return null;
  const bracketed = t.match(/^\((.+)\)$/); // (1,000) is -1000, as accountants write it
  const x = Number(bracketed ? `-${bracketed[1]}` : t);
  return Number.isFinite(x) ? x : NaN;
}

/** An amount as shown once its box is left: 1200000 becomes 1,200,000. Anything that isn't a number is left as typed. */
export function tidyAmount(text: string): string {
  const x = parseAmount(text);
  return x === null || Number.isNaN(x) ? text : x.toLocaleString("en-US", { maximumFractionDigits: 6 });
}

export type RowState =
  /** Nothing entered: left out. */
  | { kind: "blank" }
  /** Something is missing or wrong: stops a run. */
  | { kind: "problem"; message: string }
  /** A 0% chance: counted as 0. */
  | { kind: "off" }
  /**
   * mean is the expected value (chance x average impact); chance is 0 to 1; params are the
   * distribution's values; fixed means a three-point impact with min = max; share is the fraction retained.
   */
  | { kind: "ok"; mean: number; chance: number; params: number[]; fixed: boolean; share: number };

/** "a", "a and b", "a, b and c". */
const listed = (words: string[]) => (words.length < 2 ? words.join("") : `${words.slice(0, -1).join(", ")} and ${words[words.length - 1]}`);

export function riskState(row: RiskEvent): RowState {
  const def = DISTRIBUTIONS[row.dist];
  const values = row.values.slice(0, def.params.length).map(parseAmount);
  const chance = parseAmount(row.chance);
  if (values.every((v) => v === null) && chance === null) {
    return row.name.trim() ? { kind: "problem", message: "Enter the chance and the impact." } : { kind: "blank" };
  }
  if (chance === null) return { kind: "problem", message: "Enter the chance it happens (%)." };
  if (Number.isNaN(chance) || chance < 0 || chance > 100) return { kind: "problem", message: "Chance must be from 0 to 100%." };
  if (values.some((v) => v !== null && Number.isNaN(v))) return { kind: "problem", message: "Use numbers only." };
  if (values.some((v) => v === null)) {
    return { kind: "problem", message: isThreePoint(row.dist) ? "Enter the min, most likely and max impact." : `Enter ${listed(valueLabels(row.dist).map((l) => l.toLowerCase()))}.` };
  }
  const params = values as number[];
  let fixed = false;
  if (isThreePoint(row.dist)) {
    const [a, m, b] = params;
    if (!(a <= m && m <= b)) return { kind: "problem", message: "Needs min ≤ most likely ≤ max." };
    if (a < 0) return { kind: "problem", message: "Impacts must be 0 or more." };
    fixed = a === b;
  } else {
    // The distribution's own rules, e.g. "Std dev must be greater than 0."
    const wrong = def.check(params);
    if (wrong) return { kind: "problem", message: wrong };
  }
  const share = retainedShare(row);
  if (Number.isNaN(share)) return { kind: "problem", message: parseAmount(row.retained) === null ? "Enter the % retained." : "Retained must be from 0 to 100%." };
  if (chance === 0) return { kind: "off" };
  const p = chance / 100;
  const impact = fixed ? params[1] : def.mean(params);
  if (!Number.isFinite(impact)) return { kind: "problem", message: "These values don't give a usable average." };
  return { kind: "ok", mean: p * impact, chance: p, params, fixed, share };
}

/** The deterministic figures shown above the table. */
export function summarise(project: Project) {
  let expected = 0, retained = 0, count = 0, problems = 0;
  for (const row of project.risks) {
    const s = riskState(row);
    if (s.kind === "problem") problems++;
    if (s.kind !== "ok") continue;
    expected += s.mean;
    retained += s.mean * s.share;
    count++;
  }
  return {
    /** Sum of chance x average impact. */
    expected,
    /** The part of it the agency keeps, and the part passed to the private partner. */
    retained,
    transferred: expected - retained,
    count,
    problems,
  };
}

/** The expected value behind each output of a run, by the output's name. */
export const expectedByOutput = (t: ReturnType<typeof summarise>): Record<string, number> => ({
  [OUTPUT_TOTAL]: t.expected,
  [OUTPUT_RETAINED]: t.retained,
  [OUTPUT_TRANSFERRED]: t.transferred,
});

// ---------------------------------------------------------------------------
// The register as a workbook snapshot for the engine
// ---------------------------------------------------------------------------
/** A sheet built cell by cell; `formula` is the cell's content as Excel would report it. */
class Grid {
  private cells = new Map<string, { formula: unknown; value: unknown }>();
  private rows = 0;
  private cols = 0;
  constructor(readonly name: string) {}
  /** row and col are zero-based. For a constant, give the value only. */
  set(row: number, col: number, value: unknown, formula: unknown = value) {
    this.cells.set(`${row},${col}`, { formula, value });
    this.rows = Math.max(this.rows, row + 1);
    this.cols = Math.max(this.cols, col + 1);
  }
  get empty() {
    return this.cells.size === 0;
  }
  snapshot(): SheetSnapshot {
    const formulas: unknown[][] = [], values: unknown[][] = [];
    for (let r = 0; r < this.rows; r++) {
      formulas.push(Array.from({ length: this.cols }, (_, c) => this.cells.get(`${r},${c}`)?.formula ?? ""));
      values.push(Array.from({ length: this.cols }, (_, c) => this.cells.get(`${r},${c}`)?.value ?? ""));
    }
    return { name: this.name, row0: 0, col0: 0, formulas, values };
  }
}

const quote = (s: string) => `"${s.replace(/"/g, '""')}"`;
const colLetter = (n: number) => {
  let s = "";
  for (n += 1; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + ((n - 1) % 26)) + s;
  return s;
};

export interface BuiltModel {
  snapshot: ModelSnapshot;
  /** What stops a run, in plain words. Empty when the register can be simulated. */
  problems: string[];
}

export function buildModel(project: Project): BuiltModel {
  const problems: string[] = [];
  const register = new Grid("Risk Register"), summary = new Grid("Summary"), corr = new Grid("Correlations");
  /** Simulated rows in table order: the name the engine knows each by. */
  const simulated: { id: string; name: string }[] = [];

  // Columns: A name, B the simulated cost, C the share retained, D the retained part, E the transferred part.
  let sum = 0, kept = 0, passed = 0, rows = 0, anyKept = false, anyPassed = false;
  project.risks.forEach((row, i) => {
    const s = riskState(row);
    const name = row.name.trim() || `Risk ${i + 1}`;
    if (s.kind === "problem") problems.push(`${name}: ${s.message}`);
    if (s.kind !== "ok") return;
    // A PERT impact (and any fixed one) is SIM.EVENT(chance, min, most likely, max). Every other
    // distribution takes the chance as its last argument: SIM.NORMAL(mean, sd, name, chance).
    const formula =
      row.dist === "PERT" || s.fixed
        ? `=SIM.EVENT(${s.chance}, ${s.params.join(", ")}, ${quote(name)})`
        : `=SIM.${row.dist}(${s.params.join(", ")}, ${quote(name)}, ${s.chance})`;
    // Worked out exactly as the engine will (B x C, then B - D), and added in row order as SUM
    // does, so the engine's base-case check agrees to the last digit.
    const keptPart = s.mean * s.share, passedPart = s.mean - keptPart;
    register.set(rows, 0, name);
    register.set(rows, 1, s.mean, formula);
    register.set(rows, 2, s.share);
    register.set(rows, 3, keptPart, `=B${rows + 1}*C${rows + 1}`);
    register.set(rows, 4, passedPart, `=B${rows + 1}-D${rows + 1}`);
    simulated.push({ id: row.id, name });
    sum += s.mean;
    kept += keptPart;
    passed += passedPart;
    anyKept ||= s.share > 0;
    anyPassed ||= s.share < 1;
    rows++;
  });
  if (rows) {
    register.set(rows, 0, "Total");
    register.set(rows, 1, sum, `=SUM(B1:B${rows})`);
    register.set(rows, 3, kept, `=SUM(D1:D${rows})`);
    register.set(rows, 4, passed, `=SUM(E1:E${rows})`);
    // The total first. Its two parts are only outputs when the risks are split between the parties.
    const outputs: [string, string, number][] = [[OUTPUT_TOTAL, "B", sum]];
    if (anyKept && anyPassed) outputs.push([OUTPUT_RETAINED, "D", kept], [OUTPUT_TRANSFERRED, "E", passed]);
    outputs.forEach(([name, col, value], i) => {
      summary.set(i, 0, name);
      summary.set(i, 1, value, `=SIM.OUTPUT('Risk Register'!${col}${rows + 1}, ${quote(name)})`);
    });
  } else if (!problems.length) {
    problems.push("Add at least one risk event with a chance above 0%.");
  }

  // Correlations: one matrix of every risk that is correlated with another, names across the top
  // and down the side. Risks with no correlations stay out of it (they're independent anyway).
  const rho = new Map<string, number>();
  const involved = new Set<string>();
  for (let i = 0; i < simulated.length; i++) {
    for (let j = i + 1; j < simulated.length; j++) {
      const a = simulated[i], b = simulated[j];
      const x = parseAmount(project.correlations[pairKey(a.id, b.id)] ?? "");
      if (x === null || x === 0) continue;
      if (Number.isNaN(x) || x < -1 || x > 1) {
        problems.push(`The correlation between "${a.name}" and "${b.name}" must be a number from -1 to 1.`);
        continue;
      }
      rho.set(pairKey(a.id, b.id), x);
      involved.add(a.id).add(b.id);
    }
  }
  const inMatrix = simulated.filter((s) => involved.has(s.id));
  // The engine matches matrix rows to risks by name.
  const allNames = simulated.map((s) => s.name.toLowerCase());
  for (const n of new Set(inMatrix.map((s) => s.name))) {
    if (allNames.filter((x) => x === n.toLowerCase()).length > 1) problems.push(`Two risks are called "${n}". Give them different names so they can be correlated.`);
  }
  const k = inMatrix.length;
  if (k) {
    corr.set(0, 0, `Correlation matrix (${k} inputs)`, `=SIM.CORRELATION(B2:${colLetter(1 + k)}${2 + k})`);
    inMatrix.forEach((a, i) => {
      corr.set(1, 2 + i, a.name);
      corr.set(2 + i, 1, a.name);
      inMatrix.forEach((b, j) => corr.set(2 + i, 2 + j, i === j ? 1 : rho.get(pairKey(a.id, b.id)) ?? 0));
    });
  }

  const sheets = [summary, register, corr].filter((s) => !s.empty).map((s) => s.snapshot());
  return { snapshot: { sheets }, problems: [...new Set(problems)] };
}

// ---------------------------------------------------------------------------
// Saving and loading
// ---------------------------------------------------------------------------
const text = (x: unknown) => (typeof x === "string" ? x : typeof x === "number" && Number.isFinite(x) ? String(x) : "");
/** A distribution an impact can follow, by its id; anything else is PERT. */
const impactDist = (x: unknown): DistId => (typeof x === "string" && isDistId(x) && IMPACT_DISTS.includes(x) ? x : "PERT");

/** A project from browser storage; anything missing or of the wrong type is replaced, never trusted. */
export function reviveProject(raw: unknown): Project | null {
  if (!raw || typeof raw !== "object") return null;
  const p = raw as Record<string, unknown>;
  if (!Array.isArray(p.risks)) return null;
  const rows = (list: unknown[]) => list.filter((r): r is Record<string, unknown> => !!r && typeof r === "object");
  const risks: RiskEvent[] = rows(p.risks).map((r) => ({
    id: text(r.id) || newId(), name: text(r.name), notes: text(r.notes), chance: text(r.chance),
    // Registers kept from before the full list of distributions had a shape (PERT or Triangular) and min / most likely / max.
    dist: impactDist(r.dist ?? r.shape),
    values: padValues(Array.isArray(r.values) ? r.values.map(text) : [text(r.min), text(r.likely), text(r.max)]),
    // Registers kept from before allocation are all retained.
    allocation: r.allocation === "transferred" || r.allocation === "shared" ? r.allocation : "retained",
    retained: text(r.retained),
  }));
  const ids = new Set(risks.map((r) => r.id));
  const correlations: Correlations = {};
  if (p.correlations && typeof p.correlations === "object") {
    for (const [key, value] of Object.entries(p.correlations as Record<string, unknown>)) {
      const [a, b] = key.split("|");
      if (ids.has(a) && ids.has(b) && a !== b && text(value).trim()) correlations[pairKey(a, b)] = text(value);
    }
  }
  // Registers kept from before the matrix: each group had one strength between every pair.
  for (const g of rows(Array.isArray(p.links) ? p.links : [])) {
    const members = (Array.isArray(g.members) ? g.members : []).filter((m): m is string => typeof m === "string" && ids.has(m));
    members.forEach((a, i) => members.slice(i + 1).forEach((b) => (correlations[pairKey(a, b)] ??= text(g.strength) || "0.5")));
  }
  return { version: 1, name: text(p.name), risks, correlations, budget: text(p.budget) };
}
