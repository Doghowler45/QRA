/**
 * Rank correlation between inputs (Iman–Conover, 1982).
 *
 * Each input keeps exactly its own sampled values (so its distribution, and
 * Latin Hypercube stratification, are untouched); only the order of the values
 * across iterations changes, so that the rank correlations match the target.
 */
import normalQ from "@stdlib/stats-base-dists-normal-quantile";

type Matrix = number[][];

/** Lower-triangular Cholesky factor of a symmetric matrix, or null if it isn't positive definite. */
export function cholesky(a: Matrix): Matrix | null {
  const n = a.length;
  const l: Matrix = Array.from({ length: n }, () => new Array<number>(n).fill(0));
  for (let i = 0; i < n; i++) {
    for (let j = 0; j <= i; j++) {
      let s = a[i][j];
      for (let k = 0; k < j; k++) s -= l[i][k] * l[j][k];
      if (i === j) {
        if (s <= 1e-12) return null;
        l[i][i] = Math.sqrt(s);
      } else {
        l[i][j] = s / l[j][j];
      }
    }
  }
  return l;
}

/** Eigen-decomposition of a symmetric matrix (cyclic Jacobi). */
function eigenSymmetric(a: Matrix): { values: number[]; vectors: Matrix } {
  const n = a.length;
  const m = a.map((r) => r.slice());
  const v: Matrix = Array.from({ length: n }, (_, i) => Array.from({ length: n }, (_, j) => (i === j ? 1 : 0)));
  for (let sweep = 0; sweep < 100; sweep++) {
    let off = 0;
    for (let p = 0; p < n; p++) for (let q = p + 1; q < n; q++) off += m[p][q] ** 2;
    if (off < 1e-20) break;
    for (let p = 0; p < n; p++) {
      for (let q = p + 1; q < n; q++) {
        if (Math.abs(m[p][q]) < 1e-15) continue;
        const theta = (m[q][q] - m[p][p]) / (2 * m[p][q]);
        const t = Math.sign(theta || 1) / (Math.abs(theta) + Math.sqrt(theta * theta + 1));
        const c = 1 / Math.sqrt(t * t + 1), s = t * c;
        for (let k = 0; k < n; k++) {
          const mkp = m[k][p], mkq = m[k][q];
          m[k][p] = c * mkp - s * mkq;
          m[k][q] = s * mkp + c * mkq;
        }
        for (let k = 0; k < n; k++) {
          const mpk = m[p][k], mqk = m[q][k];
          m[p][k] = c * mpk - s * mqk;
          m[q][k] = s * mpk + c * mqk;
        }
        for (let k = 0; k < n; k++) {
          const vkp = v[k][p], vkq = v[k][q];
          v[k][p] = c * vkp - s * vkq;
          v[k][q] = s * vkp + c * vkq;
        }
      }
    }
  }
  return { values: m.map((r, i) => r[i]), vectors: v };
}

/**
 * Nearest valid correlation matrix: clip negative eigenvalues, then rescale to a
 * unit diagonal. Used when a matrix isn't positive definite (inconsistent coefficients).
 */
export function nearestCorrelation(a: Matrix): Matrix {
  const n = a.length;
  const { values, vectors } = eigenSymmetric(a);
  const clipped = values.map((x) => Math.max(x, 1e-6));
  const b: Matrix = Array.from({ length: n }, (_, i) =>
    Array.from({ length: n }, (_, j) => vectors[i].reduce((s, _, k) => s + vectors[i][k] * clipped[k] * vectors[j][k], 0)),
  );
  const d = b.map((r, i) => Math.sqrt(r[i]));
  return b.map((r, i) => r.map((x, j) => (i === j ? 1 : x / (d[i] * d[j]))));
}

function ranksOf(xs: ArrayLike<number>): Int32Array {
  const idx = Array.from({ length: xs.length }, (_, i) => i).sort((a, b) => xs[a] - xs[b]);
  const r = new Int32Array(xs.length);
  idx.forEach((i, rank) => (r[i] = rank));
  return r;
}

function pearson(a: ArrayLike<number>, b: ArrayLike<number>): number {
  const n = a.length;
  let ma = 0, mb = 0;
  for (let i = 0; i < n; i++) { ma += a[i]; mb += b[i]; }
  ma /= n; mb /= n;
  let sab = 0, saa = 0, sbb = 0;
  for (let i = 0; i < n; i++) {
    const da = a[i] - ma, db = b[i] - mb;
    sab += da * db; saa += da * da; sbb += db * db;
  }
  return saa && sbb ? sab / Math.sqrt(saa * sbb) : 0;
}

export function spearman(a: ArrayLike<number>, b: ArrayLike<number>): number {
  return pearson(ranksOf(a), ranksOf(b));
}

/** Reorders each column of `u` (u[input][iteration]) in place so its rank correlations match `target`. */
export function imanConover(u: Float64Array[], target: Matrix, rand: () => number): void {
  const k = u.length, n = u[0]?.length ?? 0;
  if (k < 2 || n < 3) return;

  // 1. Scores: van der Waerden normal scores, randomly permuted per column.
  const base = Array.from({ length: n }, (_, i) => normalQ((i + 1) / (n + 1), 0, 1));
  const s: Float64Array[] = Array.from({ length: k }, () => {
    const col = Float64Array.from(base);
    for (let i = n - 1; i > 0; i--) {
      const j = Math.floor(rand() * (i + 1));
      const t = col[i]; col[i] = col[j]; col[j] = t;
    }
    return col;
  });

  // 2. Remove the scores' accidental correlation (E), then impose the target (C):  T = S · inv(Qᵀ) · Pᵀ
  const e: Matrix = Array.from({ length: k }, (_, i) => Array.from({ length: k }, (_, j) => (i === j ? 1 : pearson(s[i], s[j]))));
  const q = cholesky(e) ?? cholesky(nearestCorrelation(e))!;
  const p = cholesky(target)!;
  // W = inv(Qᵀ)·Pᵀ, computed by back-substitution since Qᵀ is upper triangular.
  const w: Matrix = Array.from({ length: k }, () => new Array<number>(k).fill(0));
  for (let c = 0; c < k; c++) {
    for (let r = k - 1; r >= 0; r--) {
      let sum = p[c][r]; // (Pᵀ)[r][c]
      for (let m = r + 1; m < k; m++) sum -= q[m][r] * w[m][c]; // (Qᵀ)[r][m] = q[m][r]
      w[r][c] = sum / q[r][r];
    }
  }
  const t: Float64Array[] = Array.from({ length: k }, () => new Float64Array(n));
  for (let i = 0; i < n; i++) {
    for (let c = 0; c < k; c++) {
      let sum = 0;
      for (let m = 0; m < k; m++) sum += s[m][i] * w[m][c];
      t[c][i] = sum;
    }
  }

  // 3. Give each input's own draws the rank order of its T column.
  for (let c = 0; c < k; c++) {
    const sorted = Float64Array.from(u[c]).sort();
    const r = ranksOf(t[c]);
    for (let i = 0; i < n; i++) u[c][i] = sorted[r[i]];
  }
}
