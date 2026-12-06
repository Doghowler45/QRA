/** Request and result shapes for a simulation run (page <-> engine). */

/** Everything the engine needs from the workbook: each sheet's used range. */
export interface SheetSnapshot {
  name: string;
  /** Zero-based row and column of the used range's top-left cell. */
  row0: number;
  col0: number;
  formulas: unknown[][];
  values: unknown[][];
}

export interface ModelSnapshot {
  sheets: SheetSnapshot[];
}

export type Sampling = "lhs" | "mc";

export interface RunSettings {
  /** Iterations per simulation; with autoStop, the maximum. */
  iterations: number;
  seed: number;
  sampling: Sampling;
  /** Run in batches of 1,000 and stop once every output's mean and P90 are stable. */
  autoStop?: boolean;
}

export const ITERATION_CHOICES = [1000, 5000, 10000, 50000];
export const MAX_ITERATIONS = 100000;

export interface RiskInputInfo {
  cell: string;
  name: string;
  dist: string;
  /** Parameters as evaluated for the base case (a list for range parameters). */
  params: (number | number[])[];
  /** A risk event: SIM.EVENT, or a distribution with a chance argument. */
  event?: boolean;
  /** What was actually sampled in the (first) simulation. */
  sampled?: InputSampleStats;
}

export interface InputSampleStats {
  mean: number;
  sd: number;
  min: number;
  max: number;
  p10: number;
  p50: number;
  p90: number;
  /** Risk events only: the share of iterations in which it happened (was not 0). */
  occurred?: number;
}

export interface OutputStats {
  /** Iterations that gave a number (errors are left out of every statistic). */
  n: number;
  mean: number;
  /** Half-width of the 95% confidence interval of the mean (convergence). */
  meanCI: number;
  sd: number;
  min: number;
  max: number;
  /** Keys p1, p5, p10, p25, p50, p75, p80, p90, p95, p99. */
  percentiles: Record<string, number>;
  /** Sample skewness, as Excel's SKEW: above 0 means a longer tail of high values. */
  skewness: number;
  /** Sample excess kurtosis, as Excel's KURT: above 0 means heavier tails than a normal curve. */
  kurtosis: number;
  /** Mean of the results at or below P10, and at or above P90. */
  lowTailMean: number;
  highTailMean: number;
  /** Share of iterations below zero. */
  probNegative: number;
}

export interface OutputResult {
  cell: string;
  name: string;
  /** Iterations that produced an error value (excluded from the statistics). */
  errors: number;
  stats: OutputStats;
  histogram: { from: number; to: number; counts: number[] };
  /** 201 values: the 0th, 0.5th, ... 100th percentiles (for the S-curve and probability read-outs). */
  quantiles: number[];
  /**
   * Inputs ranked by absolute Spearman rank correlation with this output.
   * `share` is each input's contribution to the output's variance: its squared
   * rank correlation as a fraction of all inputs' (they add up to 1).
   */
  sensitivity: { name: string; cell: string; correlation: number; share: number }[];
  /** Output range this output belongs to (third argument of SIM.OUTPUT), for trend charts. */
  group?: string;
  /**
   * Mean of this output when each input is in each of its 10 deciles (top inputs only).
   * Drives the spider chart; deciles 1 and 10 give the change-in-mean tornado.
   */
  byDecile: { name: string; cell: string; means: number[] }[];
  /** Inputs that are unusually high or low when this output is in its top / bottom 10%. */
  scenarios: { top: ScenarioDriver[]; bottom: ScenarioDriver[] };
  /** Sampled input values against this output, for the top drivers (up to 300 points each). */
  scatter: { name: string; cell: string; points: [number, number][] }[];
}

export interface ScenarioDriver {
  name: string;
  cell: string;
  /** Average percentile of the input in those iterations (50 = typical). */
  avgPercentile: number;
  /** How unusual that is (standard errors from 50). */
  z: number;
}

export interface SimulationResult {
  /** "Simulation 1", ... */
  name: string;
  /** Value of each SIM.SCENARIO input in this simulation. */
  scenarioValues: { cell: string; name: string; value: number }[];
  outputs: OutputResult[];
}

export interface CorrelationInfo {
  /** The =SIM.CORRELATION cell. */
  cell: string;
  inputs: string[];
  /** True when the coefficients were inconsistent and the nearest valid matrix was used. */
  adjusted: boolean;
  /** Largest gap between a target and the achieved rank correlation. */
  maxDifference: number;
}

export interface RunResult {
  ok: true;
  /** Identifies this run's iterations on the server (for exporting them). */
  runId: string;
  settings: RunSettings;
  seconds: number;
  formulasEvaluated: number;
  inputs: RiskInputInfo[];
  /** Outputs of the first simulation (the only one unless SIM.SCENARIO is used). */
  outputs: OutputResult[];
  /** Every simulation, when SIM.SCENARIO defines more than one. */
  simulations: SimulationResult[];
  convergence: { autoStop: boolean; converged: boolean; iterations: number };
  correlations: CorrelationInfo[];
  warnings: string[];
}

export interface IterationPage {
  total: number;
  columns: string[];
  rows: (number | null)[][];
}

export interface RunFailure {
  ok: false;
  error: string;
  details?: string[];
}
