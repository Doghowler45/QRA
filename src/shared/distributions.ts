/**
 * The distributions the SIM.* functions can draw from: one definition shared by
 * the simulation engine and the page. This file has no dependencies. The means
 * below are what a SIM cell shows outside a simulation (the base case), and the
 * engine uses the very same functions, so the two always agree exactly.
 */

export type DistId =
  // continuous
  | "PERT" | "TRIANGULAR" | "NORMAL" | "LOGNORMAL" | "LOGNORMAL2" | "UNIFORM"
  | "BETA" | "BETAGENERAL" | "GAMMA" | "ERLANG" | "EXPONENTIAL" | "WEIBULL"
  | "STUDENT" | "CHISQ" | "LOGISTIC" | "LOGLOGISTIC" | "PARETO" | "GUMBEL" | "LAPLACE" | "RAYLEIGH"
  // discrete
  | "BERNOULLI" | "BINOMIAL" | "POISSON" | "GEOMETRIC" | "NEGBINOMIAL" | "HYPERGEOMETRIC" | "DUNIFORM"
  // risk events and custom shapes
  | "EVENT" | "DISCRETE" | "CUMULATIVE" | "HISTOGRAM";

/** A scalar parameter, or a list of numbers taken from a range. */
export type Param = number | number[];

export interface DistParam {
  key: string;
  label: string;
  /** The parameter is a range of numbers (e.g. the values of a discrete distribution). */
  array?: boolean;
}

export type DistGroup = "Common" | "Continuous" | "Discrete" | "Risk events and custom";

export interface DistDef {
  id: DistId;
  label: string;
  group: DistGroup;
  /** One line describing the distribution, for a picker. */
  hint: string;
  params: DistParam[];
  /** Integer outcomes (drawn as bars in the preview). */
  discrete?: boolean;
  /** Value shown in the cell outside a simulation: the distribution's mean. */
  mean(p: Param[]): number;
  /** null when the parameters are valid, otherwise a short message. */
  check(p: Param[]): string | null;
}

// ---------------------------------------------------------------------------
// Helpers
// ---------------------------------------------------------------------------
const n = (p: Param[], i: number) => p[i] as number;
const arr = (p: Param[], i: number) => p[i] as number[];
const isInt = (x: number) => Number.isInteger(x);
const ordered = (min: number, mode: number, max: number) =>
  !(min < max) ? "Min must be less than max." : mode < min || mode > max ? "Most likely must be between min and max." : null;
const positive = (x: number, what: string) => (x > 0 ? null : `${what} must be greater than 0.`);
const probability = (x: number, what = "Probability") => (x >= 0 && x <= 1 ? null : `${what} must be between 0 and 1 (e.g. 0.3 for 30%).`);
const first = (...checks: (string | null)[]) => checks.find((c) => c) ?? null;

/** Gamma function (Lanczos approximation), used for Weibull and log-logistic means. */
export function gammaFn(z: number): number {
  if (z < 0.5) return Math.PI / (Math.sin(Math.PI * z) * gammaFn(1 - z));
  const g = 7;
  const c = [0.99999999999980993, 676.5203681218851, -1259.1392167224028, 771.32342877765313, -176.61502916214059, 12.507343278686905, -0.13857109526572012, 9.9843695780195716e-6, 1.5056327351493116e-7];
  z -= 1;
  let x = c[0];
  for (let i = 1; i < g + 2; i++) x += c[i] / (z + i);
  const t = z + g + 0.5;
  return Math.sqrt(2 * Math.PI) * t ** (z + 0.5) * Math.exp(-t) * x;
}

const pertMean = (a: number, m: number, b: number) => (a + 4 * m + b) / 6;

/** Checks for value / probability lists (DISCRETE, HISTOGRAM). */
function weights(ps: number[], what: string): string | null {
  if (!ps.length) return `${what} can't be empty.`;
  if (ps.some((x) => !(x >= 0))) return `${what} can't be negative.`;
  if (!(ps.reduce((a, b) => a + b, 0) > 0)) return `${what} must add up to more than 0.`;
  return null;
}

/** Cumulative distribution points: min, values..., max with probabilities 0, cum..., 1. */
export function cumulativePoints(p: Param[]): { x: number[]; c: number[] } {
  return { x: [n(p, 0), ...arr(p, 2), n(p, 1)], c: [0, ...arr(p, 3), 1] };
}

// ---------------------------------------------------------------------------
// Definitions
// ---------------------------------------------------------------------------
export const DISTRIBUTIONS = {} as Record<DistId, DistDef>;
function def(id: DistId, d: Omit<DistDef, "id">) {
  DISTRIBUTIONS[id] = { id, ...d };
}

const MIN = { key: "min", label: "Min" }, MODE = { key: "mode", label: "Most likely" }, MAX = { key: "max", label: "Max" };

// Common
def("PERT", {
  label: "PERT", group: "Common", params: [MIN, MODE, MAX],
  hint: "Expert estimate: min, most likely, max. Smooth, less weight on the extremes.",
  mean: (p) => pertMean(n(p, 0), n(p, 1), n(p, 2)),
  check: (p) => ordered(n(p, 0), n(p, 1), n(p, 2)),
});
def("TRIANGULAR", {
  label: "Triangular", group: "Common", params: [MIN, MODE, MAX],
  hint: "Min, most likely, max with straight sides. More weight on the extremes than PERT.",
  mean: (p) => (n(p, 0) + n(p, 1) + n(p, 2)) / 3,
  check: (p) => ordered(n(p, 0), n(p, 1), n(p, 2)),
});
def("NORMAL", {
  label: "Normal", group: "Common", params: [{ key: "mean", label: "Mean" }, { key: "sd", label: "Std dev" }],
  hint: "Symmetric bell curve: mean and standard deviation.",
  mean: (p) => n(p, 0),
  check: (p) => positive(n(p, 1), "Std dev"),
});
def("LOGNORMAL", {
  label: "Lognormal", group: "Common", params: [{ key: "mean", label: "Mean" }, { key: "sd", label: "Std dev" }],
  hint: "Positive and skewed right, e.g. costs or durations: mean and standard deviation.",
  mean: (p) => n(p, 0),
  check: (p) => first(positive(n(p, 0), "Mean"), positive(n(p, 1), "Std dev")),
});
def("UNIFORM", {
  label: "Uniform", group: "Common", params: [MIN, MAX],
  hint: "Every value between min and max equally likely.",
  mean: (p) => (n(p, 0) + n(p, 1)) / 2,
  check: (p) => (n(p, 0) < n(p, 1) ? null : "Min must be less than max."),
});

// Continuous
def("LOGNORMAL2", {
  label: "Lognormal (log parameters)", group: "Continuous", params: [{ key: "mu", label: "Mean of ln" }, { key: "sigma", label: "Std dev of ln" }],
  hint: "Lognormal given the mean and standard deviation of the logarithm.",
  mean: (p) => Math.exp(n(p, 0) + n(p, 1) ** 2 / 2),
  check: (p) => positive(n(p, 1), "Std dev of ln"),
});
def("BETA", {
  label: "Beta", group: "Continuous", params: [{ key: "a", label: "Alpha" }, { key: "b", label: "Beta" }],
  hint: "Values between 0 and 1, e.g. a proportion: two shape parameters.",
  mean: (p) => n(p, 0) / (n(p, 0) + n(p, 1)),
  check: (p) => first(positive(n(p, 0), "Alpha"), positive(n(p, 1), "Beta")),
});
def("BETAGENERAL", {
  label: "Beta (general)", group: "Continuous", params: [{ key: "a", label: "Alpha" }, { key: "b", label: "Beta" }, MIN, MAX],
  hint: "Beta shape stretched between min and max.",
  mean: (p) => n(p, 2) + ((n(p, 3) - n(p, 2)) * n(p, 0)) / (n(p, 0) + n(p, 1)),
  check: (p) => first(positive(n(p, 0), "Alpha"), positive(n(p, 1), "Beta"), n(p, 2) < n(p, 3) ? null : "Min must be less than max."),
});
def("GAMMA", {
  label: "Gamma", group: "Continuous", params: [{ key: "shape", label: "Shape" }, { key: "scale", label: "Scale" }],
  hint: "Positive and skewed, e.g. claim sizes or waiting times: shape and scale.",
  mean: (p) => n(p, 0) * n(p, 1),
  check: (p) => first(positive(n(p, 0), "Shape"), positive(n(p, 1), "Scale")),
});
def("ERLANG", {
  label: "Erlang", group: "Continuous", params: [{ key: "k", label: "Stages (k)" }, { key: "scale", label: "Scale" }],
  hint: "Total time of k stages, each exponential with the given scale.",
  mean: (p) => n(p, 0) * n(p, 1),
  check: (p) => first(isInt(n(p, 0)) && n(p, 0) >= 1 ? null : "Stages must be a whole number of 1 or more.", positive(n(p, 1), "Scale")),
});
def("EXPONENTIAL", {
  label: "Exponential", group: "Continuous", params: [{ key: "mean", label: "Mean" }],
  hint: "Time between random events: the mean time.",
  mean: (p) => n(p, 0),
  check: (p) => positive(n(p, 0), "Mean"),
});
def("WEIBULL", {
  label: "Weibull", group: "Continuous", params: [{ key: "shape", label: "Shape" }, { key: "scale", label: "Scale" }],
  hint: "Time to failure, e.g. equipment life: shape and scale.",
  mean: (p) => n(p, 1) * gammaFn(1 + 1 / n(p, 0)),
  check: (p) => first(positive(n(p, 0), "Shape"), positive(n(p, 1), "Scale")),
});
def("STUDENT", {
  label: "Student t", group: "Continuous", params: [{ key: "df", label: "Degrees of freedom" }],
  hint: "Like a normal centred on 0, with heavier tails.",
  mean: () => 0,
  check: (p) => (n(p, 0) > 1 ? null : "Degrees of freedom must be greater than 1."),
});
def("CHISQ", {
  label: "Chi-squared", group: "Continuous", params: [{ key: "df", label: "Degrees of freedom" }],
  hint: "Sum of squared standard normals.",
  mean: (p) => n(p, 0),
  check: (p) => positive(n(p, 0), "Degrees of freedom"),
});
def("LOGISTIC", {
  label: "Logistic", group: "Continuous", params: [{ key: "mean", label: "Mean" }, { key: "scale", label: "Scale" }],
  hint: "Bell-shaped like the normal, with heavier tails.",
  mean: (p) => n(p, 0),
  check: (p) => positive(n(p, 1), "Scale"),
});
def("LOGLOGISTIC", {
  label: "Log-logistic", group: "Continuous", params: [{ key: "scale", label: "Scale (median)" }, { key: "shape", label: "Shape" }],
  hint: "Positive and skewed right, heavier tail than lognormal.",
  mean: (p) => (n(p, 0) * Math.PI) / n(p, 1) / Math.sin(Math.PI / n(p, 1)),
  check: (p) => first(positive(n(p, 0), "Scale"), n(p, 1) > 1 ? null : "Shape must be greater than 1 (otherwise the mean is infinite)."),
});
def("PARETO", {
  label: "Pareto", group: "Continuous", params: [{ key: "shape", label: "Shape" }, { key: "min", label: "Min" }],
  hint: "Heavy right tail above a minimum, e.g. large losses.",
  mean: (p) => (n(p, 0) * n(p, 1)) / (n(p, 0) - 1),
  check: (p) => first(n(p, 0) > 1 ? null : "Shape must be greater than 1 (otherwise the mean is infinite).", positive(n(p, 1), "Min")),
});
def("GUMBEL", {
  label: "Extreme value (Gumbel)", group: "Continuous", params: [{ key: "mode", label: "Location" }, { key: "scale", label: "Scale" }],
  hint: "Largest of many values, e.g. peak flood or annual maximum.",
  mean: (p) => n(p, 0) + n(p, 1) * 0.5772156649015329,
  check: (p) => positive(n(p, 1), "Scale"),
});
def("LAPLACE", {
  label: "Laplace", group: "Continuous", params: [{ key: "mean", label: "Mean" }, { key: "scale", label: "Scale" }],
  hint: "Sharp peak at the mean with exponential tails.",
  mean: (p) => n(p, 0),
  check: (p) => positive(n(p, 1), "Scale"),
});
def("RAYLEIGH", {
  label: "Rayleigh", group: "Continuous", params: [{ key: "sigma", label: "Scale" }],
  hint: "Magnitude of a 2-D random vector, e.g. wind speed.",
  mean: (p) => n(p, 0) * Math.sqrt(Math.PI / 2),
  check: (p) => positive(n(p, 0), "Scale"),
});

// Discrete
def("BERNOULLI", {
  label: "Bernoulli (yes/no)", group: "Discrete", discrete: true, params: [{ key: "p", label: "Probability" }],
  hint: "1 with the given probability, otherwise 0.",
  mean: (p) => n(p, 0),
  check: (p) => probability(n(p, 0)),
});
def("BINOMIAL", {
  label: "Binomial", group: "Discrete", discrete: true, params: [{ key: "trials", label: "Trials" }, { key: "p", label: "Probability" }],
  hint: "Number of successes in a number of independent trials.",
  mean: (p) => n(p, 0) * n(p, 1),
  check: (p) => first(isInt(n(p, 0)) && n(p, 0) >= 0 ? null : "Trials must be a whole number.", probability(n(p, 1))),
});
def("POISSON", {
  label: "Poisson", group: "Discrete", discrete: true, params: [{ key: "mean", label: "Mean count" }],
  hint: "Number of events in a period, e.g. incidents per year.",
  mean: (p) => n(p, 0),
  check: (p) => positive(n(p, 0), "Mean count"),
});
def("GEOMETRIC", {
  label: "Geometric", group: "Discrete", discrete: true, params: [{ key: "p", label: "Probability" }],
  hint: "Number of failures before the first success.",
  mean: (p) => (1 - n(p, 0)) / n(p, 0),
  check: (p) => (n(p, 0) > 0 && n(p, 0) <= 1 ? null : "Probability must be more than 0 and at most 1."),
});
def("NEGBINOMIAL", {
  label: "Negative binomial", group: "Discrete", discrete: true, params: [{ key: "r", label: "Successes" }, { key: "p", label: "Probability" }],
  hint: "Number of failures before a number of successes.",
  mean: (p) => (n(p, 0) * (1 - n(p, 1))) / n(p, 1),
  check: (p) => first(positive(n(p, 0), "Successes"), n(p, 1) > 0 && n(p, 1) <= 1 ? null : "Probability must be more than 0 and at most 1."),
});
def("HYPERGEOMETRIC", {
  label: "Hypergeometric", group: "Discrete", discrete: true,
  params: [{ key: "N", label: "Population" }, { key: "K", label: "Successes in population" }, { key: "n", label: "Sample size" }],
  hint: "Successes in a sample drawn without replacement.",
  mean: (p) => (n(p, 2) * n(p, 1)) / n(p, 0),
  check: (p) =>
    [n(p, 0), n(p, 1), n(p, 2)].every((x) => isInt(x) && x >= 0) && n(p, 1) <= n(p, 0) && n(p, 2) <= n(p, 0)
      ? null
      : "Use whole numbers, with successes and sample size no larger than the population.",
});
def("DUNIFORM", {
  label: "Discrete uniform", group: "Discrete", discrete: true, params: [MIN, MAX],
  hint: "Every whole number from min to max equally likely.",
  mean: (p) => (n(p, 0) + n(p, 1)) / 2,
  check: (p) => (isInt(n(p, 0)) && isInt(n(p, 1)) && n(p, 0) <= n(p, 1) ? null : "Min and max must be whole numbers, min no larger than max."),
});

// Risk events and custom shapes
def("EVENT", {
  label: "Risk event", group: "Risk events and custom",
  params: [{ key: "p", label: "Probability" }, MIN, MODE, MAX],
  hint: "Happens with a probability; if it does, the impact is PERT(min, most likely, max). Shows the expected value.",
  mean: (p) => n(p, 0) * (n(p, 1) === n(p, 3) ? n(p, 2) : pertMean(n(p, 1), n(p, 2), n(p, 3))),
  check: (p) =>
    first(
      probability(n(p, 0)),
      n(p, 1) === n(p, 3) && n(p, 2) === n(p, 1) ? null : ordered(n(p, 1), n(p, 2), n(p, 3)),
      n(p, 1) >= 0 ? null : "Impacts must be 0 or more.",
    ),
});
def("DISCRETE", {
  label: "Discrete (values and weights)", group: "Risk events and custom",
  params: [{ key: "values", label: "Values", array: true }, { key: "weights", label: "Probabilities", array: true }],
  hint: "Specific outcomes with their probabilities, from two ranges.",
  mean: (p) => {
    const v = arr(p, 0), w = arr(p, 1), t = w.reduce((a, b) => a + b, 0);
    return v.reduce((s, x, i) => s + x * w[i], 0) / t;
  },
  check: (p) => (arr(p, 0).length !== arr(p, 1).length ? "Values and probabilities must be the same size." : weights(arr(p, 1), "Probabilities")),
});
def("CUMULATIVE", {
  label: "Cumulative (custom curve)", group: "Risk events and custom",
  params: [MIN, MAX, { key: "values", label: "Values", array: true }, { key: "cum", label: "Cumulative probabilities", array: true }],
  hint: "A custom S-curve: values and the chance of being at or below each.",
  mean: (p) => {
    const { x, c } = cumulativePoints(p);
    let m = 0;
    for (let i = 0; i < x.length - 1; i++) m += ((x[i] + x[i + 1]) / 2) * (c[i + 1] - c[i]);
    return m;
  },
  check: (p) => {
    const { x, c } = cumulativePoints(p);
    if (arr(p, 2).length !== arr(p, 3).length) return "Values and cumulative probabilities must be the same size.";
    for (let i = 1; i < x.length; i++) if (!(x[i] >= x[i - 1])) return "Values must increase from min to max.";
    for (let i = 1; i < c.length; i++) if (!(c[i] >= c[i - 1]) || c[i] > 1) return "Cumulative probabilities must increase, between 0 and 1.";
    return n(p, 0) < n(p, 1) ? null : "Min must be less than max.";
  },
});
def("HISTOGRAM", {
  label: "Histogram (custom shape)", group: "Risk events and custom",
  params: [MIN, MAX, { key: "weights", label: "Bar heights", array: true }],
  hint: "Equal-width bars from min to max with the heights you give.",
  mean: (p) => {
    const w = arr(p, 2), t = w.reduce((a, b) => a + b, 0), width = (n(p, 1) - n(p, 0)) / w.length;
    return w.reduce((s, h, i) => s + (n(p, 0) + width * (i + 0.5)) * h, 0) / t;
  },
  check: (p) => (n(p, 0) < n(p, 1) ? weights(arr(p, 2), "Bar heights") : "Min must be less than max."),
});

export const DIST_ORDER = Object.keys(DISTRIBUTIONS) as DistId[];
export const DIST_GROUPS: DistGroup[] = ["Common", "Continuous", "Discrete", "Risk events and custom"];

export function isDistId(name: string): name is DistId {
  return Object.prototype.hasOwnProperty.call(DISTRIBUTIONS, name);
}

/** Distributions that take single values only (no range parameters). */
export const isScalar = (id: DistId) => DISTRIBUTIONS[id].params.every((p) => !p.array);

/**
 * The optional last argument of every distribution except EVENT (which has its own
 * probability): the chance, 0 to 1, that the input happens at all; otherwise it's 0.
 * =SIM.TRIANGULAR(50, 120, 300, "Ground conditions", 0.3) is a risk event with a triangular impact.
 */
export const chanceCheck = (c: number) => probability(c, "Chance");
export const supportsChance = (id: DistId) => id !== "EVENT";
/** What the cell shows outside a simulation: the mean, times the chance if there is one. */
export const shownValue = (id: DistId, p: Param[], chance?: number) => DISTRIBUTIONS[id].mean(p) * (chance ?? 1);

/**
 * Builds the cell formula for an input, e.g. =SIM.PERT(80, 100, 140, "Unit cost").
 * With a chance (a number or a cell reference) it's a risk event: =SIM.PERT(80, 100, 140, "Delay", 0.3).
 */
export function inputFormula(id: DistId, params: (number | string)[], name?: string, chance?: number | string): string {
  const args = params.map((p) => String(p));
  const label = name?.trim() ? `"${name.trim().replace(/"/g, '""')}"` : null;
  if (chance !== undefined) args.push(label ?? '""', String(chance));
  else if (label) args.push(label);
  return `=SIM.${id}(${args.join(", ")})`;
}
