/**
 * Charts for the results: hand-rolled SVG, drawn 300 units wide and scaled to their card.
 * Specs (dataviz skill): thin marks, 2px surface gap between bars, 4px rounded
 * data-ends, 2px lines, 10% area wash, hairline solid grid, text in text tokens,
 * hover read-outs, and every value also available in a table.
 * Colours come from CSS variables so light and dark mode are both selected.
 */
import { useState, type MouseEvent } from "react";
import { DISTRIBUTIONS, type DistId } from "../shared/distributions";
import { density, quantile } from "../shared/distMath";
import type { OutputResult } from "../shared/risk";

// ---------------------------------------------------------------------------
// Number formatting
// ---------------------------------------------------------------------------
export function fmt(x: number): string {
  if (!Number.isFinite(x)) return "error";
  const a = Math.abs(x);
  if (a >= 1e9) return `${(x / 1e9).toFixed(a >= 1e10 ? 1 : 2)}B`;
  if (a >= 1e6) return `${(x / 1e6).toFixed(a >= 1e7 ? 1 : 2)}M`;
  if (a >= 1e4) return `${(x / 1e3).toFixed(a >= 1e5 ? 0 : 1)}K`;
  if (a >= 100) return Math.round(x).toLocaleString("en-US");
  if (a >= 1) return Number(x.toPrecision(4)).toString();
  if (a === 0) return "0";
  return Number(x.toPrecision(3)).toString();
}

export const pct = (p: number) => `${(p * 100).toFixed(p < 0.01 || p > 0.99 ? 1 : 0)}%`;

/** About `count` round tick values covering [lo, hi]. */
export function niceTicks(lo: number, hi: number, count: number): number[] {
  if (!(hi > lo)) return [lo];
  const raw = (hi - lo) / count;
  const mag = 10 ** Math.floor(Math.log10(raw));
  const step = [1, 2, 2.5, 5, 10].map((m) => m * mag).find((s) => s >= raw) ?? raw;
  const out: number[] = [];
  for (let t = Math.ceil(lo / step) * step; t <= hi + step * 1e-9; t += step) out.push(Number(t.toPrecision(12)));
  return out;
}

/** Probability that the output is at or below t, from its 201 percentiles. */
export function probBelow(q: number[], t: number): number {
  if (t < q[0]) return 0;
  if (t >= q[q.length - 1]) return 1;
  for (let i = 0; i < q.length - 1; i++) {
    if (t >= q[i] && t < q[i + 1]) {
      const span = q[i + 1] - q[i];
      return (i + (span > 0 ? (t - q[i]) / span : 0)) / (q.length - 1);
    }
  }
  return 1;
}

const W = 300;

/** Column with a 4px rounded top, square at the baseline. */
export const column =(x: number, y: number, w: number, base: number) => {
  const r = Math.min(4, w / 2, base - y);
  return `M${x},${base}V${y + r}Q${x},${y} ${x + r},${y}H${x + w - r}Q${x + w},${y} ${x + w},${y + r}V${base}Z`;
};

// ---------------------------------------------------------------------------
// Distribution preview (Add input)
// ---------------------------------------------------------------------------
export function DistributionPreview({ dist, params }: { dist: DistId; params: number[] }) {
  const H = 120, padT = 18, padB = 22, padX = 8;
  const valid = params.every(Number.isFinite) && !DISTRIBUTIONS[dist].check(params);
  if (!valid) return <div className="chart-empty muted small">Enter valid values to see the shape.</div>;

  const def = DISTRIBUTIONS[dist];
  let lo = quantile(dist, params, 0.001), hi = quantile(dist, params, 0.999);
  if (def.discrete) {
    lo -= 0.5;
    hi += 0.5;
  }
  const span = hi - lo || 1;
  const X = (x: number) => padX + ((x - lo) / span) * (W - 2 * padX);
  // Discrete distributions: one bar per whole number (when there aren't too many).
  const ints = def.discrete ? Array.from({ length: Math.round(hi - lo) }, (_, i) => Math.round(lo + 0.5) + i) : [];
  const bars = ints.length > 0 && ints.length <= 120;
  const xs = bars ? ints : Array.from({ length: 121 }, (_, i) => lo + (span * i) / 120);
  const ys = xs.map((x) => density(dist, params, x));
  const maxY = Math.max(...ys.filter(Number.isFinite)) || 1;
  const Y = (y: number) => H - padB - (Math.min(y, maxY) / maxY) * (H - padT - padB);
  const line = xs.map((x, i) => `${i ? "L" : "M"}${X(x).toFixed(1)},${Y(ys[i]).toFixed(1)}`).join("");
  const area = `${line}L${X(xs[xs.length - 1])},${H - padB}L${X(xs[0])},${H - padB}Z`;
  const barW = bars ? Math.max(1, Math.min(24, (W - 2 * padX) / ints.length - 2)) : 0;
  const marks = [
    { label: "P10", v: quantile(dist, params, 0.1) },
    { label: "P50", v: quantile(dist, params, 0.5) },
    { label: "P90", v: quantile(dist, params, 0.9) },
  ];
  const mean = DISTRIBUTIONS[dist].mean(params);

  return (
    <figure className="chart">
      <svg viewBox={`0 0 ${W} ${H}`} width="100%" role="img" aria-label={`${DISTRIBUTIONS[dist].label} distribution, P10 ${fmt(marks[0].v)}, P50 ${fmt(marks[1].v)}, P90 ${fmt(marks[2].v)}`}>
        {bars ? (
          xs.map((x, i) => {
            const y = Y(ys[i]);
            return y < H - padB ? <path key={x} d={column(X(x) - barW / 2, y, barW, H - padB)} className="viz-bar" /> : null;
          })
        ) : (
          <>
            <path d={area} className="viz-area" />
            <path d={line} className="viz-line" />
          </>
        )}
        <line x1={padX} x2={W - padX} y1={H - padB} y2={H - padB} className="viz-axis" />
        {marks.map((m) => (
          <g key={m.label}>
            <line x1={X(m.v)} x2={X(m.v)} y1={padT - 4} y2={H - padB} className="viz-grid" />
            <text x={X(m.v)} y={padT - 7} textAnchor="middle" className="viz-label">{m.label}</text>
          </g>
        ))}
        <text x={padX} y={H - 6} className="viz-tick">{fmt(lo)}</text>
        <text x={W - padX} y={H - 6} textAnchor="end" className="viz-tick">{fmt(hi)}</text>
      </svg>
      <figcaption className="chart-values">
        <span>P10 <b>{fmt(marks[0].v)}</b></span>
        <span>P50 <b>{fmt(marks[1].v)}</b></span>
        <span>P90 <b>{fmt(marks[2].v)}</b></span>
        <span>Mean <b>{fmt(mean)}</b></span>
      </figcaption>
    </figure>
  );
}

// ---------------------------------------------------------------------------
// Histogram with target
// ---------------------------------------------------------------------------
export function Histogram({ out, target, marks = [] }: { out: OutputResult; target: number | null; marks?: { label: string; value: number }[] }) {
  const H = 172, padT = 20, padB = 24, padX = 8;
  const [hover, setHover] = useState<number | null>(null);
  const { from, to, counts } = out.histogram;
  const total = counts.reduce((a, b) => a + b, 0) || 1;
  const maxC = Math.max(...counts) || 1;
  const plotW = W - 2 * padX, base = H - padB;
  const bw = plotW / counts.length;
  const span = to - from || 1;
  const X = (v: number) => padX + ((v - from) / span) * plotW;
  const binLo = (i: number) => from + (span * i) / counts.length;
  const ticks = niceTicks(from, to, 3);
  let lastLabelX = -Infinity;
  const shownMarks = marks
    .filter((m) => Number.isFinite(m.value) && m.value >= from && m.value <= to)
    .sort((a, b) => a.value - b.value)
    .map((m) => {
      const x = X(m.value);
      const showLabel = x - lastLabelX >= 26 && x >= 12 && x <= W - 12;
      if (showLabel) lastLabelX = x;
      return { ...m, showLabel };
    });

  const onMove = (e: MouseEvent<SVGSVGElement>) => {
    const box = e.currentTarget.getBoundingClientRect();
    const x = ((e.clientX - box.left) / box.width) * W;
    const i = Math.floor((x - padX) / bw);
    setHover(i >= 0 && i < counts.length ? i : null);
  };

  return (
    <figure className="chart">
      <svg viewBox={`0 0 ${W} ${H}`} width="100%" role="img" aria-label={`Histogram of ${out.name}`} onMouseMove={onMove} onMouseLeave={() => setHover(null)}>
        {counts.map((c, i) => {
          const h = (c / maxC) * (base - padT);
          if (h <= 0) return null;
          const muted = target !== null && binLo(i) + span / counts.length / 2 > target;
          return (
            <path
              key={i}
              d={column(padX + i * bw + 1, base - h, Math.max(1, bw - 2), base)}
              className={`viz-bar ${muted ? "viz-bar-muted" : ""} ${hover === i ? "viz-bar-hover" : ""}`}
            />
          );
        })}
        {/* Percentile guides: dashed hairlines with their label above the plot (labels that would collide are left out). */}
        {shownMarks.map((m) => (
          <g key={m.label}>
            <line x1={X(m.value)} x2={X(m.value)} y1={padT - 4} y2={base} className="viz-mark" />
            {m.showLabel && <text x={X(m.value)} y={padT - 8} textAnchor="middle" className="viz-label">{m.label}</text>}
          </g>
        ))}
        <line x1={padX} x2={W - padX} y1={base} y2={base} className="viz-axis" />
        {ticks.map((t) => (
          <text key={t} x={X(t)} y={H - 6} textAnchor="middle" className="viz-tick">{fmt(t)}</text>
        ))}
        {target !== null && target >= from && target <= to && (
          <line x1={X(target)} x2={X(target)} y1={padT - 4} y2={base} className="viz-target" />
        )}
      </svg>
      <figcaption className="chart-readout small">
        {hover !== null
          ? `${fmt(binLo(hover))} to ${fmt(binLo(hover + 1))}: ${pct(counts[hover] / total)} of iterations`
          : target !== null
            ? "Faded bars are above the target. Hover a bar for its share."
            : "Hover a bar for its share of iterations."}
      </figcaption>
    </figure>
  );
}

// ---------------------------------------------------------------------------
// Cumulative S-curve
// ---------------------------------------------------------------------------
export function SCurve({ out, target }: { out: OutputResult; target: number | null }) {
  const H = 160, padT = 10, padB = 24, padL = 34, padR = 10;
  const [hover, setHover] = useState<number | null>(null);
  const q = out.quantiles;
  const lo = q[0], hi = q[q.length - 1], span = hi - lo || 1;
  const X = (v: number) => padL + ((v - lo) / span) * (W - padL - padR);
  const Y = (p: number) => H - padB - p * (H - padT - padB);
  const path = q.map((v, i) => `${i ? "L" : "M"}${X(v).toFixed(1)},${Y(i / (q.length - 1)).toFixed(1)}`).join("");
  const ticks = niceTicks(lo, hi, 3);

  const onMove = (e: MouseEvent<SVGSVGElement>) => {
    const box = e.currentTarget.getBoundingClientRect();
    const x = ((e.clientX - box.left) / box.width) * W;
    const v = lo + ((x - padL) / (W - padL - padR)) * span;
    setHover(v >= lo && v <= hi ? v : null);
  };
  const hp = hover !== null ? probBelow(q, hover) : null;
  const tp = target !== null ? probBelow(q, target) : null;

  return (
    <figure className="chart">
      <svg viewBox={`0 0 ${W} ${H}`} width="100%" role="img" aria-label={`Cumulative probability of ${out.name}`} onMouseMove={onMove} onMouseLeave={() => setHover(null)}>
        {[0, 0.25, 0.5, 0.75, 1].map((p) => (
          <g key={p}>
            <line x1={padL} x2={W - padR} y1={Y(p)} y2={Y(p)} className={p === 0 ? "viz-axis" : "viz-grid"} />
            <text x={padL - 6} y={Y(p) + 3} textAnchor="end" className="viz-tick">{p * 100}%</text>
          </g>
        ))}
        {ticks.map((t) => (
          <text key={t} x={X(t)} y={H - 6} textAnchor="middle" className="viz-tick">{fmt(t)}</text>
        ))}
        {target !== null && tp !== null && target >= lo && target <= hi && (
          <g>
            <line x1={X(target)} x2={X(target)} y1={padT} y2={H - padB} className="viz-target" />
            <line x1={padL} x2={X(target)} y1={Y(tp)} y2={Y(tp)} className="viz-target" />
          </g>
        )}
        <path d={path} className="viz-line" />
        {hover !== null && hp !== null && (
          <g>
            <line x1={X(hover)} x2={X(hover)} y1={padT} y2={H - padB} className="viz-crosshair" />
            <circle cx={X(hover)} cy={Y(hp)} r={4} className="viz-dot" />
          </g>
        )}
      </svg>
      <figcaption className="chart-readout small">
        {hover !== null && hp !== null
          ? `${pct(hp)} of iterations are at or below ${fmt(hover)}`
          : "Hover to read the chance of being at or below a value."}
      </figcaption>
    </figure>
  );
}

// ---------------------------------------------------------------------------
// Contribution to variance: the share of the output's spread each input explains
// ---------------------------------------------------------------------------
export function Contribution({ out, max = 8 }: { out: OutputResult; max?: number }) {
  const top = out.sensitivity.slice(0, max);
  if (!top.length) return null;
  const rest = Math.max(0, 1 - top.reduce((t, r) => t + r.share, 0));
  const rows: { key: string; name: string; share: number; pos: boolean; other?: boolean }[] = top.map((r) => ({
    key: `${r.cell}-${r.name}`, name: r.name, share: r.share, pos: r.correlation >= 0,
  }));
  if (out.sensitivity.length > max && rest > 0.005) rows.push({ key: "other", name: `${out.sensitivity.length - max} other inputs`, share: rest, pos: true, other: true });
  const rowH = 26, padT = 6, labelW = 104, valueW = 36;
  const H = padT + rows.length * rowH + 4;
  const zero = labelW + 4;
  const strongest = Math.max(...rows.map((r) => r.share), 0.01);
  const scale = (W - labelW - valueW - 8) / strongest;
  const short = (s: string) => (s.length > 19 ? `${s.slice(0, 18)}…` : s);

  return (
    <figure className="chart">
      <div className="chart-legend small">
        <span><i className="swatch swatch-pos" /> Raises {out.name}</span>
        <span><i className="swatch swatch-neg" /> Lowers it</span>
      </div>
      <svg viewBox={`0 0 ${W} ${H}`} width="100%" role="img" aria-label={`Share of the variance in ${out.name} explained by each input`}>
        {rows.map((r, i) => {
          const y = padT + i * rowH + rowH / 2;
          const len = r.share * scale;
          const rr = Math.min(4, len / 2);
          const d = `M${zero},${y - 6}H${zero + len - rr}Q${zero + len},${y - 6} ${zero + len},${y - 6 + rr}V${y + 6 - rr}Q${zero + len},${y + 6} ${zero + len - rr},${y + 6}H${zero}Z`;
          return (
            <g key={r.key}>
              <title>{`${r.name}: ${(r.share * 100).toFixed(1)}% of the variance`}</title>
              <text x={0} y={y + 4} className="viz-label">{short(r.name)}</text>
              {len > 0.5 && <path d={d} className={r.other ? "viz-other" : r.pos ? "viz-pos" : "viz-neg"} />}
              <text x={zero + len + 4} y={y + 4} className="viz-tick">{r.share >= 0.995 ? "100%" : r.share < 0.005 ? "<1%" : `${(r.share * 100).toFixed(0)}%`}</text>
            </g>
          );
        })}
        <line x1={zero} x2={zero} y1={0} y2={H} className="viz-axis" />
      </svg>
    </figure>
  );
}

// ---------------------------------------------------------------------------
// Tornado: rank correlation of each input with the output
// ---------------------------------------------------------------------------
export function Tornado({ out, max = 8 }: { out: OutputResult; max?: number }) {
  const rows = out.sensitivity.slice(0, max);
  if (!rows.length) return null;
  const rowH = 26, padT = 6, labelW = 104, valueW = 34;
  const H = padT + rows.length * rowH + 4;
  const anyNeg = rows.some((r) => r.correlation < 0), anyPos = rows.some((r) => r.correlation >= 0);
  // Zero sits mid-way when drivers go both ways, otherwise at the edge that leaves the most room.
  const zero = anyNeg && anyPos ? labelW + (W - labelW) / 2 : anyNeg ? W - 8 : labelW + 4;
  const room = anyNeg && anyPos ? (W - labelW) / 2 - valueW : W - labelW - valueW - 12;
  // Bars are scaled to the strongest driver; the printed values carry the exact correlation.
  const strongest = Math.max(...rows.map((r) => Math.abs(r.correlation)), 0.01);
  const half = room / strongest;
  const short = (s: string) => (s.length > 19 ? `${s.slice(0, 18)}…` : s);

  return (
    <figure className="chart">
      <div className="chart-legend small">
        <span><i className="swatch swatch-pos" /> Raises {out.name}</span>
        <span><i className="swatch swatch-neg" /> Lowers it</span>
      </div>
      <svg viewBox={`0 0 ${W} ${H}`} width="100%" role="img" aria-label={`Inputs that drive ${out.name}`}>
        {rows.map((r, i) => {
          const y = padT + i * rowH + rowH / 2;
          const len = Math.abs(r.correlation) * half;
          const pos = r.correlation >= 0;
          const x0 = pos ? zero : zero - len;
          const rr = Math.min(4, len / 2);
          // 12px bar, rounded at the data end only, square at the zero line.
          const d = pos
            ? `M${x0},${y - 6}H${x0 + len - rr}Q${x0 + len},${y - 6} ${x0 + len},${y - 6 + rr}V${y + 6 - rr}Q${x0 + len},${y + 6} ${x0 + len - rr},${y + 6}H${x0}Z`
            : `M${zero},${y - 6}H${x0 + rr}Q${x0},${y - 6} ${x0},${y - 6 + rr}V${y + 6 - rr}Q${x0},${y + 6} ${x0 + rr},${y + 6}H${zero}Z`;
          return (
            <g key={`${r.cell}-${r.name}`}>
              <title>{`${r.name} (${r.cell}): rank correlation ${r.correlation.toFixed(2)}`}</title>
              <text x={0} y={y + 4} className="viz-label">{short(r.name)}</text>
              {len > 0.5 && <path d={d} className={pos ? "viz-pos" : "viz-neg"} />}
              <text x={pos ? x0 + len + 4 : x0 - 4} y={y + 4} textAnchor={pos ? "start" : "end"} className="viz-tick">
                {(r.correlation >= 0 ? "+" : "") + r.correlation.toFixed(2)}
              </text>
            </g>
          );
        })}
        <line x1={zero} x2={zero} y1={0} y2={H} className="viz-axis" />
      </svg>
    </figure>
  );
}
