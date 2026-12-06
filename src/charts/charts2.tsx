/**
 * Phase 2 charts: spider, change-in-mean tornado, scatter, box plots, trend
 * (output ranges), simulation overlays, and fitting (histogram + curve, P-P / Q-Q).
 * Same specs as charts.tsx: categorical slots in fixed order with a legend for
 * two or more series, 2px lines, thin bars, hairline grid, text in text tokens.
 */
import { useState, type MouseEvent } from "react";
import type { OutputResult, OutputStats } from "../shared/risk";
import { column, fmt, niceTicks, pct } from "./charts";

const W = 300;
const SLOTS = ["var(--viz-1)", "var(--viz-2)", "var(--viz-3)", "var(--viz-4)", "var(--viz-5)", "var(--viz-6)"];
const short = (s: string, n = 18) => (s.length > n ? `${s.slice(0, n - 1)}…` : s);

function Legend({ items }: { items: string[] }) {
  return (
    <div className="chart-legend small wrap">
      {items.map((name, i) => (
        <span key={name}>
          <i className="swatch" style={{ background: SLOTS[i % SLOTS.length] }} /> {name}
        </span>
      ))}
    </div>
  );
}

// ---------------------------------------------------------------------------
// Spider: mean output by input decile
// ---------------------------------------------------------------------------
export function Spider({ out, max = 5 }: { out: OutputResult; max?: number }) {
  const rows = out.byDecile.slice(0, max);
  if (!rows.length) return null;
  const H = 170, padL = 40, padR = 10, padT = 10, padB = 26;
  const all = rows.flatMap((r) => r.means.filter(Number.isFinite));
  const lo = Math.min(...all, out.stats.mean), hi = Math.max(...all, out.stats.mean);
  const ticks = niceTicks(lo, hi, 4);
  const y0 = Math.min(lo, ticks[0]), y1 = Math.max(hi, ticks.at(-1)!);
  const X = (d: number) => padL + (d / 9) * (W - padL - padR);
  const Y = (v: number) => H - padB - ((v - y0) / (y1 - y0 || 1)) * (H - padT - padB);
  return (
    <figure className="chart">
      <svg viewBox={`0 0 ${W} ${H}`} width="100%" role="img" aria-label={`Spider chart for ${out.name}`}>
        {ticks.map((t) => (
          <g key={t}>
            <line x1={padL} x2={W - padR} y1={Y(t)} y2={Y(t)} className="viz-grid" />
            <text x={padL - 6} y={Y(t) + 3} textAnchor="end" className="viz-tick">{fmt(t)}</text>
          </g>
        ))}
        <line x1={padL} x2={W - padR} y1={Y(out.stats.mean)} y2={Y(out.stats.mean)} className="viz-axis" />
        {rows.map((r, i) => (
          <path
            key={r.cell + r.name}
            d={r.means.map((v, d) => `${d ? "L" : "M"}${X(d).toFixed(1)},${Y(v).toFixed(1)}`).join("")}
            className="viz-line"
            style={{ stroke: SLOTS[i] }}
          />
        ))}
        {[0, 4, 9].map((d) => (
          <text key={d} x={X(d)} y={H - 8} textAnchor="middle" className="viz-tick">{["Lowest 10%", "", "", "", "Middle", "", "", "", "", "Highest 10%"][d]}</text>
        ))}
      </svg>
      <Legend items={rows.map((r) => short(r.name, 24))} />
      <figcaption className="muted small">Mean {out.name} as each input moves from its lowest 10% of values to its highest. Steeper lines matter more.</figcaption>
    </figure>
  );
}

// ---------------------------------------------------------------------------
// Change in mean: output mean when each input is in its bottom vs top 10%
// ---------------------------------------------------------------------------
export function ChangeInMean({ out, max = 8 }: { out: OutputResult; max?: number }) {
  const rows = out.byDecile
    .map((r) => ({ ...r, low: r.means[0], high: r.means[9] }))
    .filter((r) => Number.isFinite(r.low) && Number.isFinite(r.high))
    .sort((a, b) => Math.abs(b.high - b.low) - Math.abs(a.high - a.low))
    .slice(0, max);
  if (!rows.length) return null;
  const rowH = 26, labelW = 104, padR = 8;
  const H = rows.length * rowH + 22;
  const m = out.stats.mean;
  const lo = Math.min(m, ...rows.flatMap((r) => [r.low, r.high])), hi = Math.max(m, ...rows.flatMap((r) => [r.low, r.high]));
  const X = (v: number) => labelW + ((v - lo) / (hi - lo || 1)) * (W - labelW - padR);
  return (
    <figure className="chart">
      <div className="chart-legend small">
        <span><i className="swatch" style={{ background: "var(--viz-1-muted)" }} /> Input in its lowest 10%</span>
        <span><i className="swatch swatch-pos" /> Highest 10%</span>
      </div>
      <svg viewBox={`0 0 ${W} ${H}`} width="100%" role="img" aria-label={`Change in mean ${out.name} by input`}>
        {rows.map((r, i) => {
          const y = 4 + i * rowH + rowH / 2;
          const seg = (v: number, cls: string) => {
            const x0 = Math.min(X(m), X(v)), w = Math.max(1, Math.abs(X(v) - X(m)));
            return <rect x={x0} y={y - 6} width={w} height={12} rx={2} className={cls} />;
          };
          return (
            <g key={r.cell + r.name}>
              <title>{`${r.name}: mean ${fmt(r.low)} when low, ${fmt(r.high)} when high`}</title>
              <text x={0} y={y + 4} className="viz-label">{short(r.name)}</text>
              {seg(r.low, "viz-bar-muted")}
              {seg(r.high, "viz-pos")}
            </g>
          );
        })}
        <line x1={X(m)} x2={X(m)} y1={0} y2={H - 18} className="viz-axis" />
        <text x={X(m)} y={H - 4} textAnchor="middle" className="viz-tick">mean {fmt(m)}</text>
      </svg>
    </figure>
  );
}

// ---------------------------------------------------------------------------
// Scatter: sampled input values against the output
// ---------------------------------------------------------------------------
export function Scatter({ points, xName, yName }: { points: [number, number][]; xName: string; yName: string }) {
  if (!points.length) return null;
  const H = 180, padL = 40, padR = 10, padT = 8, padB = 26;
  const xs = points.map((p) => p[0]), ys = points.map((p) => p[1]);
  const xt = niceTicks(Math.min(...xs), Math.max(...xs), 3), yt = niceTicks(Math.min(...ys), Math.max(...ys), 4);
  const x0 = Math.min(...xs, xt[0]), x1 = Math.max(...xs, xt.at(-1)!), y0 = Math.min(...ys, yt[0]), y1 = Math.max(...ys, yt.at(-1)!);
  const X = (v: number) => padL + ((v - x0) / (x1 - x0 || 1)) * (W - padL - padR);
  const Y = (v: number) => H - padB - ((v - y0) / (y1 - y0 || 1)) * (H - padT - padB);
  return (
    <figure className="chart">
      <svg viewBox={`0 0 ${W} ${H}`} width="100%" role="img" aria-label={`${yName} against ${xName}`}>
        {yt.map((t) => (
          <g key={t}>
            <line x1={padL} x2={W - padR} y1={Y(t)} y2={Y(t)} className="viz-grid" />
            <text x={padL - 6} y={Y(t) + 3} textAnchor="end" className="viz-tick">{fmt(t)}</text>
          </g>
        ))}
        {xt.map((t) => <text key={t} x={X(t)} y={H - 8} textAnchor="middle" className="viz-tick">{fmt(t)}</text>)}
        {points.map(([x, y], i) => <circle key={i} cx={X(x)} cy={Y(y)} r={2.5} className="viz-scatter" />)}
      </svg>
      <figcaption className="muted small">Each dot is one iteration: {xName} (across) against {yName} (up).</figcaption>
    </figure>
  );
}

// ---------------------------------------------------------------------------
// Box plots: P5-P95 whiskers, P25-P75 box, median, mean dot
// ---------------------------------------------------------------------------
export function BoxPlots({ items }: { items: { name: string; stats: OutputStats }[] }) {
  if (!items.length) return null;
  const rowH = 30, labelW = 96, padR = 10;
  const H = items.length * rowH + 22;
  const lo = Math.min(...items.map((i) => i.stats.percentiles.p5)), hi = Math.max(...items.map((i) => i.stats.percentiles.p95));
  const ticks = niceTicks(lo, hi, 3);
  const a = Math.min(lo, ticks[0]), b = Math.max(hi, ticks.at(-1)!);
  const X = (v: number) => labelW + ((v - a) / (b - a || 1)) * (W - labelW - padR);
  return (
    <figure className="chart">
      <svg viewBox={`0 0 ${W} ${H}`} width="100%" role="img" aria-label="Box plots">
        {ticks.map((t) => (
          <g key={t}>
            <line x1={X(t)} x2={X(t)} y1={0} y2={H - 18} className="viz-grid" />
            <text x={X(t)} y={H - 4} textAnchor="middle" className="viz-tick">{fmt(t)}</text>
          </g>
        ))}
        {items.map((it, i) => {
          const y = 4 + i * rowH + rowH / 2, p = it.stats.percentiles;
          return (
            <g key={it.name}>
              <title>{`${it.name}: P5 ${fmt(p.p5)}, P25 ${fmt(p.p25)}, median ${fmt(p.p50)}, P75 ${fmt(p.p75)}, P95 ${fmt(p.p95)}, mean ${fmt(it.stats.mean)}`}</title>
              <text x={0} y={y + 4} className="viz-label">{short(it.name, 16)}</text>
              <line x1={X(p.p5)} x2={X(p.p95)} y1={y} y2={y} className="viz-whisker" />
              <rect x={X(p.p25)} y={y - 8} width={Math.max(1, X(p.p75) - X(p.p25))} height={16} rx={3} className="viz-box" />
              <line x1={X(p.p50)} x2={X(p.p50)} y1={y - 8} y2={y + 8} className="viz-median" />
              <circle cx={X(it.stats.mean)} cy={y} r={3.5} className="viz-dot" />
            </g>
          );
        })}
      </svg>
      <figcaption className="muted small">Box: P25 to P75, line: median, dot: mean, whiskers: P5 to P95.</figcaption>
    </figure>
  );
}

// ---------------------------------------------------------------------------
// Trend: an output range (e.g. cash flow by year) as P10-P90 and P25-P75 bands
// ---------------------------------------------------------------------------
export function Trend({ outs }: { outs: OutputResult[] }) {
  if (outs.length < 2) return null;
  const H = 180, padL = 44, padR = 12, padT = 10, padB = 34;
  const p = (o: OutputResult, k: string) => o.stats.percentiles[k];
  const lo = Math.min(...outs.map((o) => p(o, "p10"))), hi = Math.max(...outs.map((o) => p(o, "p90")));
  const ticks = niceTicks(lo, hi, 4);
  const y0 = Math.min(lo, ticks[0]), y1 = Math.max(hi, ticks.at(-1)!);
  const X = (i: number) => padL + (i / (outs.length - 1)) * (W - padL - padR);
  const Y = (v: number) => H - padB - ((v - y0) / (y1 - y0 || 1)) * (H - padT - padB);
  const band = (a: string, b: string) =>
    `${outs.map((o, i) => `${i ? "L" : "M"}${X(i)},${Y(p(o, a))}`).join("")}${[...outs].reverse().map((o, j) => `L${X(outs.length - 1 - j)},${Y(p(o, b))}`).join("")}Z`;
  return (
    <figure className="chart">
      <svg viewBox={`0 0 ${W} ${H}`} width="100%" role="img" aria-label={`Trend of ${outs[0].group}`}>
        {ticks.map((t) => (
          <g key={t}>
            <line x1={padL} x2={W - padR} y1={Y(t)} y2={Y(t)} className="viz-grid" />
            <text x={padL - 6} y={Y(t) + 3} textAnchor="end" className="viz-tick">{fmt(t)}</text>
          </g>
        ))}
        <path d={band("p10", "p90")} className="viz-band-outer" />
        <path d={band("p25", "p75")} className="viz-band-inner" />
        <path d={outs.map((o, i) => `${i ? "L" : "M"}${X(i)},${Y(p(o, "p50"))}`).join("")} className="viz-line" />
        {outs.map((o, i) => (
          <text key={o.cell} x={X(i)} y={H - 18} textAnchor={i === 0 ? "start" : i === outs.length - 1 ? "end" : "middle"} className="viz-tick">
            {short(o.name, outs.length > 4 ? 8 : 12)}
          </text>
        ))}
      </svg>
      <div className="chart-legend small">
        <span><i className="swatch" style={{ background: "var(--viz-1)", opacity: 0.15 }} /> P10–P90</span>
        <span><i className="swatch" style={{ background: "var(--viz-1)", opacity: 0.35 }} /> P25–P75</span>
        <span><i className="swatch swatch-pos" /> Median</span>
      </div>
    </figure>
  );
}

// ---------------------------------------------------------------------------
// Overlaid S-curves (compare simulations)
// ---------------------------------------------------------------------------
export function OverlayCurves({ series }: { series: { name: string; quantiles: number[] }[] }) {
  const [hover, setHover] = useState<number | null>(null);
  const H = 170, padL = 34, padR = 10, padT = 10, padB = 24;
  const lo = Math.min(...series.map((s) => s.quantiles[0])), hi = Math.max(...series.map((s) => s.quantiles.at(-1)!));
  const ticks = niceTicks(lo, hi, 3);
  const X = (v: number) => padL + ((v - lo) / (hi - lo || 1)) * (W - padL - padR);
  const Y = (q: number) => H - padB - q * (H - padT - padB);
  const onMove = (e: MouseEvent<SVGSVGElement>) => {
    const box = e.currentTarget.getBoundingClientRect();
    const x = ((e.clientX - box.left) / box.width) * W;
    setHover(x >= padL && x <= W - padR ? lo + ((x - padL) / (W - padL - padR)) * (hi - lo) : null);
  };
  return (
    <figure className="chart">
      <svg viewBox={`0 0 ${W} ${H}`} width="100%" role="img" aria-label="Simulations compared" onMouseMove={onMove} onMouseLeave={() => setHover(null)}>
        {[0, 0.5, 1].map((q) => (
          <g key={q}>
            <line x1={padL} x2={W - padR} y1={Y(q)} y2={Y(q)} className={q === 0 ? "viz-axis" : "viz-grid"} />
            <text x={padL - 6} y={Y(q) + 3} textAnchor="end" className="viz-tick">{q * 100}%</text>
          </g>
        ))}
        {ticks.map((t) => <text key={t} x={X(t)} y={H - 6} textAnchor="middle" className="viz-tick">{fmt(t)}</text>)}
        {series.map((s, i) => (
          <path key={s.name} d={s.quantiles.map((v, k) => `${k ? "L" : "M"}${X(v).toFixed(1)},${Y(k / (s.quantiles.length - 1)).toFixed(1)}`).join("")} className="viz-line" style={{ stroke: SLOTS[i % SLOTS.length] }} />
        ))}
        {hover !== null && <line x1={X(hover)} x2={X(hover)} y1={padT} y2={H - padB} className="viz-crosshair" />}
      </svg>
      <Legend items={series.map((s) => s.name)} />
      <figcaption className="chart-readout small">
        {hover !== null
          ? series.map((s) => {
              const k = s.quantiles.findIndex((v) => v > hover);
              return `${s.name}: ${pct(k < 0 ? 1 : k / (s.quantiles.length - 1))}`;
            }).join(" · ") + ` at or below ${fmt(hover)}`
          : "Hover to compare the chance of being at or below a value."}
      </figcaption>
    </figure>
  );
}

// ---------------------------------------------------------------------------
// Fitting: data histogram with the fitted curve, and P-P / Q-Q plots
// ---------------------------------------------------------------------------
export function FitHistogram({ hist, n, curve, discrete }: { hist: { from: number; to: number; counts: number[] }; n: number; curve: [number, number][]; discrete: boolean }) {
  const H = 150, pad = 8, padB = 22;
  const width = (hist.to - hist.from) / hist.counts.length || 1;
  // Bars as densities so they share a scale with the fitted curve.
  const dens = hist.counts.map((c) => c / n / (discrete ? Math.max(1, width) : width));
  const maxY = Math.max(...dens, ...curve.map((c) => c[1]).filter(Number.isFinite)) || 1;
  const X = (v: number) => pad + ((v - hist.from) / (hist.to - hist.from || 1)) * (W - 2 * pad);
  const Y = (d: number) => H - padB - (Math.min(d, maxY) / maxY) * (H - pad - padB);
  const bw = (W - 2 * pad) / hist.counts.length;
  const ticks = niceTicks(hist.from, hist.to, 3);
  return (
    <svg viewBox={`0 0 ${W} ${H}`} width="100%" role="img" aria-label="Data with fitted distribution">
      {dens.map((d, i) => (d > 0 ? <path key={i} d={column(pad + i * bw + 1, Y(d), Math.max(1, bw - 2), H - padB)} className="viz-bar-muted" /> : null))}
      <path d={curve.map(([x, y], i) => `${i ? "L" : "M"}${X(x).toFixed(1)},${Y(y).toFixed(1)}`).join("")} className="viz-line" />
      <line x1={pad} x2={W - pad} y1={H - padB} y2={H - padB} className="viz-axis" />
      {ticks.map((t) => <text key={t} x={X(t)} y={H - 6} textAnchor="middle" className="viz-tick">{fmt(t)}</text>)}
    </svg>
  );
}

export function ProbabilityPlot({ points, kind }: { points: [number, number][]; kind: "pp" | "qq" }) {
  const H = 170, padL = 40, padR = 10, padT = 8, padB = 26;
  const all = points.flat();
  const lo = kind === "pp" ? 0 : Math.min(...all), hi = kind === "pp" ? 1 : Math.max(...all);
  const X = (v: number) => padL + ((v - lo) / (hi - lo || 1)) * (W - padL - padR);
  const Y = (v: number) => H - padB - ((v - lo) / (hi - lo || 1)) * (H - padT - padB);
  const ticks = kind === "pp" ? [0, 0.5, 1] : niceTicks(lo, hi, 3);
  const label = (t: number) => (kind === "pp" ? `${t * 100}%` : fmt(t));
  return (
    <figure className="chart">
      <svg viewBox={`0 0 ${W} ${H}`} width="100%" role="img" aria-label={kind === "pp" ? "P-P plot" : "Q-Q plot"}>
        {ticks.map((t) => (
          <g key={t}>
            <line x1={padL} x2={W - padR} y1={Y(t)} y2={Y(t)} className="viz-grid" />
            <text x={padL - 6} y={Y(t) + 3} textAnchor="end" className="viz-tick">{label(t)}</text>
            <text x={X(t)} y={H - 8} textAnchor="middle" className="viz-tick">{label(t)}</text>
          </g>
        ))}
        <line x1={X(lo)} y1={Y(lo)} x2={X(hi)} y2={Y(hi)} className="viz-axis" />
        {points.map(([a, b], i) => <circle key={i} cx={X(a)} cy={Y(b)} r={2.5} className="viz-scatter" />)}
      </svg>
      <figcaption className="muted small">
        {kind === "pp" ? "Data probability (across) vs fitted (up)." : "Data values (across) vs fitted values (up)."} Points on the diagonal mean a good fit.
      </figcaption>
    </figure>
  );
}
