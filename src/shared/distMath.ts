/**
 * Quantile (inverse CDF) and density functions for the simulation's
 * distributions. Most come from stdlib (Apache-2.0); note its parameterisations:
 * gamma and exponential take a RATE (1/scale), Weibull takes (shape, scale),
 * Pareto type 1 takes (shape, min), geometric and negative binomial count failures.
 */
import normalQ from "@stdlib/stats-base-dists-normal-quantile";
import normalPdf from "@stdlib/stats-base-dists-normal-pdf";
import triQ from "@stdlib/stats-base-dists-triangular-quantile";
import triPdf from "@stdlib/stats-base-dists-triangular-pdf";
import betaQ from "@stdlib/stats-base-dists-beta-quantile";
import betaPdf from "@stdlib/stats-base-dists-beta-pdf";
import uniQ from "@stdlib/stats-base-dists-uniform-quantile";
import uniPdf from "@stdlib/stats-base-dists-uniform-pdf";
import lognormalQ from "@stdlib/stats-base-dists-lognormal-quantile";
import lognormalPdf from "@stdlib/stats-base-dists-lognormal-pdf";
import gammaQ from "@stdlib/stats-base-dists-gamma-quantile";
import gammaPdf from "@stdlib/stats-base-dists-gamma-pdf";
import expQ from "@stdlib/stats-base-dists-exponential-quantile";
import expPdf from "@stdlib/stats-base-dists-exponential-pdf";
import weibullQ from "@stdlib/stats-base-dists-weibull-quantile";
import weibullPdf from "@stdlib/stats-base-dists-weibull-pdf";
import tQ from "@stdlib/stats-base-dists-t-quantile";
import tPdf from "@stdlib/stats-base-dists-t-pdf";
import chisqQ from "@stdlib/stats-base-dists-chisquare-quantile";
import chisqPdf from "@stdlib/stats-base-dists-chisquare-pdf";
import logisticQ from "@stdlib/stats-base-dists-logistic-quantile";
import logisticPdf from "@stdlib/stats-base-dists-logistic-pdf";
import paretoQ from "@stdlib/stats-base-dists-pareto-type1-quantile";
import paretoPdf from "@stdlib/stats-base-dists-pareto-type1-pdf";
import gumbelQ from "@stdlib/stats-base-dists-gumbel-quantile";
import gumbelPdf from "@stdlib/stats-base-dists-gumbel-pdf";
import laplaceQ from "@stdlib/stats-base-dists-laplace-quantile";
import laplacePdf from "@stdlib/stats-base-dists-laplace-pdf";
import rayleighQ from "@stdlib/stats-base-dists-rayleigh-quantile";
import rayleighPdf from "@stdlib/stats-base-dists-rayleigh-pdf";
import dunifQ from "@stdlib/stats-base-dists-discrete-uniform-quantile";
import dunifPmf from "@stdlib/stats-base-dists-discrete-uniform-pmf";
import bernoulliQ from "@stdlib/stats-base-dists-bernoulli-quantile";
import bernoulliPmf from "@stdlib/stats-base-dists-bernoulli-pmf";
import binomialQ from "@stdlib/stats-base-dists-binomial-quantile";
import binomialPmf from "@stdlib/stats-base-dists-binomial-pmf";
import poissonQ from "@stdlib/stats-base-dists-poisson-quantile";
import poissonPmf from "@stdlib/stats-base-dists-poisson-pmf";
import geometricQ from "@stdlib/stats-base-dists-geometric-quantile";
import geometricPmf from "@stdlib/stats-base-dists-geometric-pmf";
import negbinQ from "@stdlib/stats-base-dists-negative-binomial-quantile";
import negbinPmf from "@stdlib/stats-base-dists-negative-binomial-pmf";
import hyperQ from "@stdlib/stats-base-dists-hypergeometric-quantile";
import hyperPmf from "@stdlib/stats-base-dists-hypergeometric-pmf";
import { cumulativePoints, type DistId, type Param } from "./distributions";

const n = (p: Param[], i: number) => p[i] as number;
const arr = (p: Param[], i: number) => p[i] as number[];

/** PERT = scaled Beta with shape from (min, mode, max). */
const pertShape = (a: number, m: number, b: number) => [1 + (4 * (m - a)) / (b - a), 1 + (4 * (b - m)) / (b - a)];

/** Lognormal given the mean and sd of the distribution itself (not of its logarithm). */
const logParams = (mean: number, sd: number) => {
  const sigma2 = Math.log(1 + (sd * sd) / (mean * mean));
  return [Math.log(mean) - sigma2 / 2, Math.sqrt(sigma2)];
};

const pertQ = (u: number, a: number, m: number, b: number) => {
  const [al, be] = pertShape(a, m, b);
  return a + (b - a) * betaQ(u, al, be);
};

/** Discrete values with weights: the smallest value whose cumulative weight reaches u. */
function discreteQ(values: number[], weights: number[], u: number): number {
  const pairs = values.map((v, i) => [v, weights[i]] as const).sort((x, y) => x[0] - y[0]);
  const total = pairs.reduce((s, [, w]) => s + w, 0);
  let cum = 0;
  for (const [v, w] of pairs) {
    cum += w / total;
    if (u <= cum + 1e-12) return v;
  }
  return pairs[pairs.length - 1][0];
}

/** Piecewise-linear inverse of a cumulative curve through (x[i], c[i]). */
function piecewiseQ(x: number[], c: number[], u: number): number {
  for (let i = 0; i < x.length - 1; i++) {
    if (u <= c[i + 1] || i === x.length - 2) {
      const span = c[i + 1] - c[i];
      return span > 0 ? x[i] + ((u - c[i]) / span) * (x[i + 1] - x[i]) : x[i + 1];
    }
  }
  return x[x.length - 1];
}

function histogramPoints(p: Param[]) {
  const w = arr(p, 2), total = w.reduce((a, b) => a + b, 0), width = (n(p, 1) - n(p, 0)) / w.length;
  const x = [n(p, 0)], c = [0];
  w.forEach((h, i) => {
    x.push(n(p, 0) + width * (i + 1));
    c.push(c[i] + h / total);
  });
  return { x, c, width, total, w };
}

export function quantile(id: DistId, p: Param[], u: number): number {
  switch (id) {
    case "PERT": return pertQ(u, n(p, 0), n(p, 1), n(p, 2));
    case "TRIANGULAR": return triQ(u, n(p, 0), n(p, 2), n(p, 1));
    case "NORMAL": return normalQ(u, n(p, 0), n(p, 1));
    case "LOGNORMAL": { const [mu, s] = logParams(n(p, 0), n(p, 1)); return lognormalQ(u, mu, s); }
    case "LOGNORMAL2": return lognormalQ(u, n(p, 0), n(p, 1));
    case "UNIFORM": return uniQ(u, n(p, 0), n(p, 1));
    case "BETA": return betaQ(u, n(p, 0), n(p, 1));
    case "BETAGENERAL": return n(p, 2) + (n(p, 3) - n(p, 2)) * betaQ(u, n(p, 0), n(p, 1));
    case "GAMMA": return gammaQ(u, n(p, 0), 1 / n(p, 1));
    case "ERLANG": return gammaQ(u, n(p, 0), 1 / n(p, 1));
    case "EXPONENTIAL": return expQ(u, 1 / n(p, 0));
    case "WEIBULL": return weibullQ(u, n(p, 0), n(p, 1));
    case "STUDENT": return tQ(u, n(p, 0));
    case "CHISQ": return chisqQ(u, n(p, 0));
    case "LOGISTIC": return logisticQ(u, n(p, 0), n(p, 1));
    case "LOGLOGISTIC": return n(p, 0) * (u / (1 - u)) ** (1 / n(p, 1));
    case "PARETO": return paretoQ(u, n(p, 0), n(p, 1));
    case "GUMBEL": return gumbelQ(u, n(p, 0), n(p, 1));
    case "LAPLACE": return laplaceQ(u, n(p, 0), n(p, 1));
    case "RAYLEIGH": return rayleighQ(u, n(p, 0));
    case "BERNOULLI": return bernoulliQ(u, n(p, 0));
    case "BINOMIAL": return binomialQ(u, n(p, 0), n(p, 1));
    case "POISSON": return poissonQ(u, n(p, 0));
    case "GEOMETRIC": return geometricQ(u, n(p, 0));
    case "NEGBINOMIAL": return negbinQ(u, n(p, 0), n(p, 1));
    case "HYPERGEOMETRIC": return hyperQ(u, n(p, 0), n(p, 1), n(p, 2));
    case "DUNIFORM": return dunifQ(u, n(p, 0), n(p, 1));
    case "EVENT": {
      // One draw decides both: below 1 - p the event doesn't happen; above it, the
      // rescaled draw picks the impact. A valid inverse CDF for impacts of 0 or more.
      const prob = n(p, 0);
      if (u <= 1 - prob || prob === 0) return 0;
      if (n(p, 1) === n(p, 3)) return n(p, 2);
      return pertQ((u - (1 - prob)) / prob, n(p, 1), n(p, 2), n(p, 3));
    }
    case "DISCRETE": return discreteQ(arr(p, 0), arr(p, 1), u);
    case "CUMULATIVE": { const { x, c } = cumulativePoints(p); return piecewiseQ(x, c, u); }
    case "HISTOGRAM": { const { x, c } = histogramPoints(p); return piecewiseQ(x, c, u); }
  }
}

/**
 * A draw for an input with the optional chance argument (risk events): one uniform
 * decides both. Below 1 - chance the event doesn't happen (0); above it, the
 * rescaled draw picks the value, exactly like SIM.EVENT.
 */
export function quantileWithChance(id: DistId, p: Param[], u: number, chance: number): number {
  if (chance >= 1) return quantile(id, p, u);
  if (chance <= 0 || u <= 1 - chance) return 0;
  return quantile(id, p, (u - (1 - chance)) / chance);
}

/** Density (or probability for discrete distributions) at x, for the preview chart. */
export function density(id: DistId, p: Param[], x: number): number {
  switch (id) {
    case "PERT": { const [al, be] = pertShape(n(p, 0), n(p, 1), n(p, 2)); const w = n(p, 2) - n(p, 0); return betaPdf((x - n(p, 0)) / w, al, be) / w; }
    case "TRIANGULAR": return triPdf(x, n(p, 0), n(p, 2), n(p, 1));
    case "NORMAL": return normalPdf(x, n(p, 0), n(p, 1));
    case "LOGNORMAL": { const [mu, s] = logParams(n(p, 0), n(p, 1)); return lognormalPdf(x, mu, s); }
    case "LOGNORMAL2": return lognormalPdf(x, n(p, 0), n(p, 1));
    case "UNIFORM": return uniPdf(x, n(p, 0), n(p, 1));
    case "BETA": return betaPdf(x, n(p, 0), n(p, 1));
    case "BETAGENERAL": { const w = n(p, 3) - n(p, 2); return betaPdf((x - n(p, 2)) / w, n(p, 0), n(p, 1)) / w; }
    case "GAMMA": case "ERLANG": return gammaPdf(x, n(p, 0), 1 / n(p, 1));
    case "EXPONENTIAL": return expPdf(x, 1 / n(p, 0));
    case "WEIBULL": return weibullPdf(x, n(p, 0), n(p, 1));
    case "STUDENT": return tPdf(x, n(p, 0));
    case "CHISQ": return chisqPdf(x, n(p, 0));
    case "LOGISTIC": return logisticPdf(x, n(p, 0), n(p, 1));
    case "LOGLOGISTIC": { const a = n(p, 0), b = n(p, 1); if (x <= 0) return 0; const r = (x / a) ** b; return ((b / a) * (x / a) ** (b - 1)) / (1 + r) ** 2; }
    case "PARETO": return paretoPdf(x, n(p, 0), n(p, 1));
    case "GUMBEL": return gumbelPdf(x, n(p, 0), n(p, 1));
    case "LAPLACE": return laplacePdf(x, n(p, 0), n(p, 1));
    case "RAYLEIGH": return rayleighPdf(x, n(p, 0));
    case "BERNOULLI": return bernoulliPmf(x, n(p, 0));
    case "BINOMIAL": return binomialPmf(x, n(p, 0), n(p, 1));
    case "POISSON": return poissonPmf(x, n(p, 0));
    case "GEOMETRIC": return geometricPmf(x, n(p, 0));
    case "NEGBINOMIAL": return negbinPmf(x, n(p, 0), n(p, 1));
    case "HYPERGEOMETRIC": return hyperPmf(x, n(p, 0), n(p, 1), n(p, 2));
    case "DUNIFORM": return dunifPmf(x, n(p, 0), n(p, 1));
    case "EVENT": {
      // Preview shows the impact if the event happens, scaled by its probability.
      if (n(p, 1) === n(p, 3)) return 0;
      const [al, be] = pertShape(n(p, 1), n(p, 2), n(p, 3)); const w = n(p, 3) - n(p, 1);
      return n(p, 0) * (betaPdf((x - n(p, 1)) / w, al, be) / w);
    }
    case "DISCRETE": {
      const total = arr(p, 1).reduce((a, b) => a + b, 0);
      return arr(p, 0).reduce((s, v, i) => s + (v === x ? arr(p, 1)[i] / total : 0), 0);
    }
    case "CUMULATIVE": {
      const { x: xs, c } = cumulativePoints(p);
      for (let i = 0; i < xs.length - 1; i++) if (x >= xs[i] && x < xs[i + 1]) return (c[i + 1] - c[i]) / (xs[i + 1] - xs[i] || 1);
      return 0;
    }
    case "HISTOGRAM": {
      const { width, total, w } = histogramPoints(p);
      const i = Math.floor((x - n(p, 0)) / width);
      return i >= 0 && i < w.length ? w[i] / total / width : 0;
    }
  }
}
