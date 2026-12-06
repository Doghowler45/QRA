/**
 * The results page: the headline figures, the charts (from ../charts), the
 * statistics and the downloads, laid out for a browser window. It also checks the
 * figure shown against a contingency allowance.
 */
import { useEffect, useState, type ReactNode } from "react";
import { DISTRIBUTIONS, isDistId } from "../shared/distributions";
import type { RunResult, ScenarioDriver } from "../shared/risk";
import { Contribution, Histogram, SCurve, Tornado, pct, probBelow } from "../charts/charts";
import { ChangeInMean, Scatter, Spider } from "../charts/charts2";
import { downloadableIterations } from "./engineClient";
import { money } from "./Estimate";
import { PERCENTILES, chooseExcelFile, download, fileStem, percentile, resultsCsv } from "./files";
import { resultsExcelFile } from "./resultsWorkbook";
import { OUTPUT_RETAINED, OUTPUT_TRANSFERRED, parseAmount, type Project } from "./model";

type SensView = "tornado" | "share" | "mean" | "spider";
const SENS_VIEWS: [SensView, string][] = [["tornado", "Correlation"], ["share", "Variance"], ["mean", "Mean shift"], ["spider", "Spider"]];

function Card({ title, children, wide }: { title: ReactNode; children: ReactNode; wide?: boolean }) {
  return (
    <section className={wide ? "card card-wide" : "card"}>
      <h3>{title}</h3>
      {children}
    </section>
  );
}

function DriverList({ title, drivers }: { title: string; drivers: ScenarioDriver[] }) {
  if (!drivers.length) return null;
  return (
    <>
      <p className="small driver-title">{title}</p>
      <ul className="drivers">
        {drivers.map((d) => (
          <li key={d.cell + d.name}>
            <b>{d.name}</b> is {d.avgPercentile >= 50 ? "high" : "low"}{" "}
            <span className="muted">(on average at P{d.avgPercentile.toFixed(0)} of its range)</span>
          </li>
        ))}
      </ul>
    </>
  );
}

const shapeOf = (skew: number) => (skew > 0.5 ? "longer tail of high costs" : skew < -0.5 ? "longer tail of low costs" : "roughly symmetric");
const signed = (x: number) => `${x >= 0 ? "+" : ""}${x.toFixed(2)}`;

export function QraResults({
  project, result, expected, stale, running, onRerun, onBudget,
}: {
  project: Project;
  result: RunResult;
  /** The expected value (chance x average impact, added up) behind each output, by its name. */
  expected: Record<string, number>;
  /** The risk register has changed since this run. */
  stale: boolean;
  running: boolean;
  onRerun: () => void;
  onBudget: (text: string) => void;
}) {
  const [which, setWhich] = useState(0);
  const [sensView, setSensView] = useState<SensView>("tornado");
  const [scatterIdx, setScatterIdx] = useState(0);
  const [busy, setBusy] = useState<string | null>(null);
  const [message, setMessage] = useState<{ ok: boolean; text: string } | null>(null);
  useEffect(() => {
    setWhich((w) => (w < result.outputs.length ? w : 0));
    setScatterIdx(0);
    setMessage(null);
  }, [result]);

  // The total, and its retained and transferred parts when the risks are split between the parties.
  const outputs = result.outputs;
  const out = outputs[Math.min(which, outputs.length - 1)];
  if (!out) return null;
  const expectedValue = expected[out.name] ?? 0;
  const about =
    out.name === OUTPUT_RETAINED ? "The part of the risk cost the agency keeps." : out.name === OUTPUT_TRANSFERRED ? "The part of the risk cost passed to the private partner." : null;
  const s = out.stats;
  const p = s.percentiles;
  const settings = result.settings;

  // Allowance check: the typed contingency allowance, or the expected value until one is typed.
  const typed = parseAmount(project.budget);
  const typedOk = typed !== null && !Number.isNaN(typed);
  const target = typedOk ? typed : expectedValue > 0 ? expectedValue : null;
  const within = target !== null ? probBelow(out.quantiles, target) : null;

  const cv = s.mean !== 0 ? s.sd / Math.abs(s.mean) : NaN;
  const sampled = result.inputs.filter((i) => i.sampled);
  const scatter = out.scatter[Math.min(scatterIdx, out.scatter.length - 1)];
  const facts: [string, string][] = [
    ["Expected value", money(expectedValue)],
    ["Mean (simulated)", money(s.mean)],
    ["P10", money(p.p10)],
    [Number.isFinite(cv) ? `Std dev (${pct(cv)} of the mean)` : "Std dev", money(s.sd)],
  ];

  /** The Excel report: headline figures, charts, statistics and the risks, under a name the user chooses. */
  const saveReport = async () => {
    const target = await chooseExcelFile(`${fileStem(project)} - QRA results.xlsx`);
    if (!target) return;
    setBusy("Preparing the Excel report…");
    setMessage(null);
    try {
      await target.write(await resultsExcelFile(project, result, expected));
      setMessage({ ok: true, text: `Results saved as ${target.where === "chosen" ? target.name : `${target.name} in your downloads`}: a summary with charts, statistics and the risks.` });
    } catch (err) {
      setMessage({ ok: false, text: `The report couldn't be made: ${err instanceof Error ? err.message : String(err)}` });
    } finally {
      setBusy(null);
    }
  };
  const saveResults = () => {
    download(`${fileStem(project)} - QRA results.csv`, resultsCsv(project, result, expected));
    setMessage({ ok: true, text: "Results downloaded as CSV: plain figures, no charts." });
  };
  const saveIterations = async () => {
    setBusy("Preparing the iterations…");
    setMessage(null);
    try {
      const file = await downloadableIterations(result.runId);
      if (!file) throw new Error("That run is no longer kept. Run the simulation again, then download.");
      download(`${fileStem(project)} - QRA iterations.csv`, file);
      setMessage({ ok: true, text: "Every iteration downloaded: one row per iteration, one column per risk and each total." });
    } catch (err) {
      setMessage({ ok: false, text: err instanceof Error ? err.message : String(err) });
    } finally {
      setBusy(null);
    }
  };

  return (
    <div className="qra-results">
      {stale && (
        <div className="warning stale no-print">
          <span>The risk register has changed since this run, so these results are out of date.</span>
          <button className="secondary" disabled={running} onClick={onRerun}>{running ? "Running…" : "Run again"}</button>
        </div>
      )}

      {/* Headline */}
      <section className="hero-web">
        <div className="hero-head">
          <div>
            {project.name.trim() && <p className="muted small hero-project">{project.name.trim()}</p>}
            <h2>{out.name}</h2>
            {about && <p className="muted hero-about">{about}</p>}
          </div>
          {outputs.length > 1 && (
            <div className="seg fit no-print" role="radiogroup" aria-label="Which part of the risk to show">
              {outputs.map((o, i) => (
                <button key={o.cell} className={which === i ? "seg-on" : ""} role="radio" aria-checked={which === i} onClick={() => { setWhich(i); setScatterIdx(0); }}>
                  {o.name}
                </button>
              ))}
            </div>
          )}
        </div>
        <div className="tiles">
          {([["P50", p.p50, "Even chance of being under or over"], ["P80", p.p80, "A common contingency level"], ["P90", p.p90, "A conservative contingency level"]] as [string, number, string][]).map(
            ([label, v, note]) => (
              <div className="tile" key={label}>
                <span className="tile-label">{label}</span>
                <span className="tile-value">{money(v)}</span>
                <span className="tile-note">{note}</span>
              </div>
            ),
          )}
        </div>
        <dl className="facts">
          {facts.map(([label, v]) => (
            <div key={label}>
              <dt>{label}</dt>
              <dd>{v}</dd>
            </div>
          ))}
        </dl>
      </section>

      <div className="card-flow">
        {outputs.length > 1 && (
          <Card title="Retained and transferred">
            <table className="data-table">
              <thead>
                <tr><th></th><th>Expected</th><th>P50</th><th>P80</th><th>P90</th></tr>
              </thead>
              <tbody>
                {outputs.map((o, i) => (
                  <tr key={o.cell} className={i === which ? "current" : undefined}>
                    <th>{o.name}</th>
                    <td>{money(expected[o.name] ?? o.stats.mean)}</td>
                    <td>{money(o.stats.percentiles.p50)}</td>
                    <td>{money(o.stats.percentiles.p80)}</td>
                    <td>{money(o.stats.percentiles.p90)}</td>
                  </tr>
                ))}
              </tbody>
            </table>
            <span className="muted small">
              Expected values add up to the total. P50, P80 and P90 don't: the two parts rarely have a bad outcome in the same iteration, so each part's
              P80 is worked out on its own.
            </span>
          </Card>
        )}
        <Card title="Is the contingency enough?">
          <div className="field">
            <label htmlFor="budget">Contingency allowance</label>
            <input
              id="budget"
              inputMode="decimal"
              placeholder={expectedValue > 0 ? `${money(expectedValue)} (expected value)` : "e.g. 250,000"}
              value={project.budget}
              onChange={(e) => onBudget(e.target.value)}
            />
            {project.budget.trim() !== "" && !typedOk && <span className="error-text small">Enter the allowance as a number.</span>}
            {!typedOk && target !== null && <span className="muted small">Compared with the expected value of the {out.name.toLowerCase()} until you type an allowance.</span>}
          </div>
          {target !== null && within !== null ? (
            <>
              <p className="target-answer">
                <b>{pct(within)}</b> chance the {out.name.toLowerCase()} is {money(target)} or less
              </p>
              <table className="data-table">
                <thead>
                  <tr><th>Confidence</th><th>{out.name}</th><th>Extra needed</th></tr>
                </thead>
                <tbody>
                  {(["p50", "p80", "p90"] as const).map((k) => {
                    const gap = p[k] - target;
                    return (
                      <tr key={k}>
                        <th>{k.toUpperCase()}</th>
                        <td>{money(p[k])}</td>
                        <td>{gap > 0 ? `+${money(gap)}` : "Covered"}</td>
                      </tr>
                    );
                  })}
                </tbody>
              </table>
            </>
          ) : (
            <span className="muted small">Type the contingency you hold to see the chance it covers the risks.</span>
          )}
        </Card>

        <Card title="Chance of the cost being at or below">
          <SCurve out={out} target={target} />
        </Card>

        <Card title="Distribution">
          <Histogram out={out} target={target} marks={[{ label: "P10", value: p.p10 }, { label: "P50", value: p.p50 }, { label: "P90", value: p.p90 }]} />
        </Card>

        {out.sensitivity.length > 0 && (
          <Card title={`What drives ${out.name}`}>
            <div className="seg fit no-print" role="radiogroup" aria-label="Sensitivity view">
              {SENS_VIEWS.map(([id, label]) => (
                <button key={id} className={sensView === id ? "seg-on" : ""} role="radio" aria-checked={sensView === id} onClick={() => setSensView(id)}>
                  {label}
                </button>
              ))}
            </div>
            {sensView === "tornado" && (
              <>
                <p className="muted small card-note">The biggest risks are at the top; longer bars matter more.</p>
                <Tornado out={out} />
              </>
            )}
            {sensView === "share" && (
              <>
                <p className="muted small card-note">How much of the spread in {out.name} each risk explains. The shares add up to 100%.</p>
                <Contribution out={out} />
              </>
            )}
            {sensView === "mean" && (
              <>
                <p className="muted small card-note">Mean {out.name} when each risk is in its lowest vs highest 10% of values.</p>
                <ChangeInMean out={out} />
              </>
            )}
            {sensView === "spider" && <Spider out={out} />}
          </Card>
        )}

        {sampled.length > 0 && (
          <Card title="Risks as sampled">
            <span className="muted small">What each risk actually cost in this run: a check that it behaves as you intended.</span>
            <table className="data-table">
              <thead>
                <tr><th>Risk</th><th>Mean</th><th>P10</th><th>P90</th></tr>
              </thead>
              <tbody>
                {sampled.map((i) => (
                  <tr key={`${i.cell}-${i.name}`}>
                    <th title={isDistId(i.dist) ? DISTRIBUTIONS[i.dist].label : i.dist}>
                      {i.name}
                      {i.sampled!.occurred !== undefined && <span className="hint">happened in {pct(i.sampled!.occurred)} of iterations</span>}
                    </th>
                    <td>{money(i.sampled!.mean)}</td>
                    <td>{money(i.sampled!.p10)}</td>
                    <td>{money(i.sampled!.p90)}</td>
                  </tr>
                ))}
              </tbody>
            </table>
          </Card>
        )}

        <Card title="Statistics">
          <table className="stats-table">
            <tbody>
              <tr><th>Mean</th><td>{money(s.mean)}</td></tr>
              <tr><th>Mean, 95% confidence</th><td>± {money(s.meanCI)}</td></tr>
              <tr><th>Std deviation</th><td>{money(s.sd)}</td></tr>
              <tr><th>Skewness <span className="hint">{shapeOf(s.skewness)}</span></th><td>{signed(s.skewness)}</td></tr>
              <tr><th>Minimum</th><td>{money(s.min)}</td></tr>
              {PERCENTILES.map((n) => (
                <tr key={n}><th>P{n}{n === 50 ? " (median)" : ""}</th><td>{money(percentile(out, n))}</td></tr>
              ))}
              <tr><th>Maximum</th><td>{money(s.max)}</td></tr>
              <tr><th>Mean of the highest 10%</th><td>{money(s.highTailMean)}</td></tr>
              <tr><th>Iterations</th><td>{s.n.toLocaleString("en-US")}</td></tr>
              {out.errors > 0 && <tr><th>Iterations with errors</th><td>{out.errors.toLocaleString("en-US")}</td></tr>}
            </tbody>
          </table>
        </Card>

        {(out.scenarios.top.length > 0 || out.scenarios.bottom.length > 0) && (
          <Card title="What's true in the extremes">
            <DriverList title={`When ${out.name} is in its top 10%:`} drivers={out.scenarios.top} />
            <DriverList title={`When ${out.name} is in its bottom 10%:`} drivers={out.scenarios.bottom} />
          </Card>
        )}

        {scatter && (
          <Card title="Scatter">
            {out.scatter.length > 1 && (
              <select className="no-print" value={scatterIdx} onChange={(e) => setScatterIdx(Number(e.target.value))} aria-label="Risk to plot">
                {out.scatter.map((x, i) => (
                  <option key={x.cell + x.name} value={i}>{x.name}</option>
                ))}
              </select>
            )}
            <Scatter points={scatter.points} xName={scatter.name} yName={out.name} />
          </Card>
        )}

        {result.correlations.length > 0 && (
          <Card title="Correlations applied">
            {result.correlations.map((c) => (
              <p key={c.cell} className="small corr-line">
                Between {c.inputs.length} risks: {c.inputs.join(", ")}
                <span className="muted">
                  {" "}· the run came within {c.maxDifference.toFixed(2)} of the values you set{c.adjusted ? " (after adjusting them to the nearest consistent set)" : ""}
                </span>
              </p>
            ))}
          </Card>
        )}
      </div>

      {result.warnings.map((w) => (
        // The engine names the matrix by its place in the workbook it was handed; here that's just "the correlation matrix".
        <p key={w} className="warning small">{w.replace(/ in '?Correlations'?!\$?[A-Z]+\$?\d+/, " in the correlation matrix")}</p>
      ))}

      <section className="card save-card no-print">
        <h3>Take the results with you</h3>
        <div className="save-actions">
          <button className="primary" disabled={!!busy || stale} onClick={saveReport} title="A workbook with a summary, charts, statistics and the risks">Download results (Excel)</button>
          <button className="secondary" disabled={!!busy || stale} onClick={saveResults} title="The same figures as plain text, without charts">Download results (CSV)</button>
          <button className="secondary" disabled={!!busy} onClick={saveIterations}>Download all iterations (CSV)</button>
          <button className="secondary" disabled={!!busy} onClick={() => window.print()}>Print or save as PDF</button>
        </div>
        {stale && <span className="muted small">The risk register has changed since this run. Run again to download results that match it.</span>}
        {busy && <span className="muted small">{busy}</span>}
        {message && <span className={`${message.ok ? "ok-text" : "error-text"} small`}>{message.text}</span>}
      </section>

      <p className="muted small run-caption">
        {settings.iterations.toLocaleString("en-US")} iterations
        {result.convergence.autoStop ? (result.convergence.converged ? " (stopped when stable)" : " (maximum reached)") : ""} ·{" "}
        {settings.sampling === "lhs" ? "Latin Hypercube" : "Monte Carlo"} · seed {settings.seed} · {result.seconds.toFixed(2)} s
      </p>
    </div>
  );
}
