/** The run controls: iterations and the Run button, with sampling, seed and early stopping tucked away. */
import type { ReactNode } from "react";
import { ITERATION_CHOICES, type RunFailure, type Sampling } from "../shared/risk";

export interface Prefs {
  iterations: number;
  sampling: Sampling;
  seed: number;
  autoStop: boolean;
}

/** A section that starts closed, for options most people don't need. */
export function Fold({ title, open, children }: { title: string; open?: boolean; children: ReactNode }) {
  return (
    <details className="fold" open={open}>
      <summary>{title}</summary>
      <div className="fold-body">{children}</div>
    </details>
  );
}

export function RunBox({
  prefs, setPrefs, running, canRun, hint, onRun, failure,
}: {
  prefs: Prefs;
  setPrefs: (p: Prefs) => void;
  running: boolean;
  canRun: boolean;
  /** Why the run can't start yet, shown under the button. */
  hint: string;
  onRun: () => void;
  failure: RunFailure | null;
}) {
  return (
    <section className="run-box">
      <div className="run-row">
        <div className="field">
          <label htmlFor="iterations">Iterations</label>
          <select id="iterations" value={prefs.iterations} onChange={(e) => setPrefs({ ...prefs, iterations: Number(e.target.value) })}>
            {ITERATION_CHOICES.map((n) => (
              <option key={n} value={n}>{n.toLocaleString("en-US")}</option>
            ))}
          </select>
        </div>
        <button className="primary" disabled={running || !canRun} onClick={onRun}>
          {running ? "Running…" : "Run simulation"}
        </button>
      </div>
      {!canRun && <span className="muted small">{hint}</span>}
      {failure && (
        <div className="failure">
          <p className="error-text">{failure.error}</p>
          {failure.details && (
            <ul className="small">
              {failure.details.map((d) => (
                <li key={d}>{d}</li>
              ))}
            </ul>
          )}
        </div>
      )}
      <Fold title="Simulation options">
        <div className="param-grid" style={{ gridTemplateColumns: "1fr 0.8fr" }}>
          <div className="field">
            <label htmlFor="sampling">Sampling</label>
            <select id="sampling" value={prefs.sampling} onChange={(e) => setPrefs({ ...prefs, sampling: e.target.value as Sampling })}>
              <option value="lhs">Latin Hypercube</option>
              <option value="mc">Monte Carlo</option>
            </select>
          </div>
          <div className="field">
            <label htmlFor="seed">Seed</label>
            <input
              id="seed"
              inputMode="numeric"
              value={prefs.seed}
              onChange={(e) => setPrefs({ ...prefs, seed: Math.max(0, Math.min(2 ** 31 - 1, Math.floor(Number(e.target.value) || 0))) })}
            />
          </div>
        </div>
        <span className="muted small">The same seed gives the same results every time.</span>
        <label className="inline-check">
          <input type="checkbox" checked={prefs.autoStop} onChange={(e) => setPrefs({ ...prefs, autoStop: e.target.checked })} />
          Stop early when results are stable
        </label>
      </Fold>
    </section>
  );
}
