/** The risk register table and the correlation matrix. */
import { useEffect, useRef, type ClipboardEvent, type KeyboardEvent } from "react";
import { DISTRIBUTIONS, type DistId } from "../shared/distributions";
import {
  ALLOCATIONS, IMPACT_GROUPS, MAX_VALUES, blankRisk, isThreePoint, padValues, pairKey, parseAmount, riskState, tidyAmount, valueLabels,
  type Correlations, type Project, type RiskEvent,
} from "./model";

/** Whole amounts with thousands separators; small values keep a few digits. */
export function money(x: number): string {
  if (!Number.isFinite(x)) return "–";
  const a = Math.abs(x);
  return a >= 1000 ? Math.round(x).toLocaleString("en-US") : Number(x.toPrecision(4)).toLocaleString("en-US");
}

/**
 * The boxes of a row that take typed text, in order across the table. Their position is
 * what Enter, and a block pasted from Excel, move through: name, description, chance, then
 * the impact's values.
 */
const FIELDS = 3 + MAX_VALUES;
const readField = (row: RiskEvent, c: number) => (c === 0 ? row.name : c === 1 ? row.notes : c === 2 ? row.chance : row.values[c - 3] ?? "");
function writeField(row: RiskEvent, c: number, text: string): RiskEvent {
  if (c === 0) return { ...row, name: text };
  if (c === 1) return { ...row, notes: text };
  if (c === 2) return { ...row, chance: text };
  return { ...row, values: row.values.map((v, i) => (i === c - 3 ? text : v)) };
}

export function RiskTable({ rows, onChange }: { rows: RiskEvent[]; onChange: (rows: RiskEvent[]) => void }) {
  const table = useRef<HTMLTableElement>(null);
  /** A cell to focus once a row added by Enter or paste exists. */
  const focusNext = useRef<string | null>(null);
  useEffect(() => {
    if (!focusNext.current) return;
    table.current?.querySelector<HTMLInputElement>(`[data-cell="${focusNext.current}"]`)?.focus();
    focusNext.current = null;
  });

  const change = (r: number, next: (row: RiskEvent) => RiskEvent) => onChange(rows.map((row, i) => (i === r ? next(row) : row)));

  /** A block copied from Excel (tabs and line breaks) fills cells across and down from the one pasted into. */
  const onPaste = (e: ClipboardEvent<HTMLInputElement>, r: number, c: number) => {
    const text = e.clipboardData.getData("text/plain");
    const lines = text.replace(/\r?\n$/, "").split(/\r?\n/);
    if (lines.length < 2 && !text.includes("\t")) return; // a single value: paste as usual
    e.preventDefault();
    const next = rows.slice();
    lines.forEach((line, i) => {
      let target = next[r + i] ?? blankRisk();
      line.split("\t").forEach((value, j) => {
        if (c + j >= FIELDS) return;
        const typed = c + j >= 2 ? value.trim().replace(/%$/, "") : value.trim();
        target = writeField(target, c + j, c + j >= 3 ? tidyAmount(typed) : typed);
      });
      next[r + i] = target;
    });
    onChange(next);
  };

  /** Enter moves down the column, adding a row at the end. */
  const onKeyDown = (e: KeyboardEvent<HTMLInputElement>, r: number, c: number) => {
    if (e.key !== "Enter") return;
    e.preventDefault();
    focusNext.current = `${r + 1},${c}`;
    if (r + 1 >= rows.length) onChange([...rows, blankRisk()]);
    else table.current?.querySelector<HTMLInputElement>(`[data-cell="${r + 1},${c}"]`)?.focus();
  };

  /** A typed-text box of the table. `tidy` adds thousands separators when the box is left. */
  const box = (row: RiskEvent, r: number, c: number, label: string, id: string, opts: { numeric?: boolean; tidy?: boolean; placeholder?: string } = {}) => (
    <input
      data-cell={`${r},${c}`}
      aria-label={`${label}, ${id}`}
      inputMode={opts.numeric ? "decimal" : undefined}
      placeholder={opts.placeholder}
      value={readField(row, c)}
      onChange={(e) => change(r, (x) => writeField(x, c, e.target.value))}
      onBlur={() => {
        if (!opts.tidy) return;
        const shown = tidyAmount(readField(row, c));
        if (shown !== readField(row, c)) change(r, (x) => writeField(x, c, shown));
      }}
      onPaste={(e) => onPaste(e, r, c)}
      onKeyDown={(e) => onKeyDown(e, r, c)}
    />
  );

  /** Min / most likely / max carry over between PERT and Triangular; any other change starts the values afresh, because they mean something else. */
  const chooseDist = (r: number, dist: DistId) =>
    change(r, (row) => ({ ...row, dist, values: isThreePoint(row.dist) && isThreePoint(dist) ? row.values : padValues([]) }));

  const expected = rows.reduce((t, row) => {
    const s = riskState(row);
    return s.kind === "ok" ? t + s.mean : t;
  }, 0);

  return (
    <div className="table-wrap">
      <table className="est-table" ref={table}>
        <caption className="sr-only">Risk events</caption>
        <thead>
          <tr>
            <th className="col-id">ID</th>
            <th className="col-name">Risk event</th>
            <th className="col-notes">Cause / description</th>
            <th className="num col-chance">Chance (%)</th>
            <th className="col-dist">Impact if it happens</th>
            <th className="num col-value">Min</th>
            <th className="num col-value">Most likely</th>
            <th className="num col-value">Max</th>
            <th className="col-extra">Allocation</th>
            <th className="num col-result">Expected value</th>
            <th className="col-del" />
          </tr>
        </thead>
        <tbody>
          {rows.map((row, r) => {
            const s = riskState(row);
            const id = `R${String(r + 1).padStart(2, "0")}`;
            const labels = valueLabels(row.dist);
            // The column headings say min, most likely and max; a row with any other distribution names its own values.
            const captions = !isThreePoint(row.dist);
            return (
              <tr key={row.id} className={s.kind === "problem" ? "has-problem" : undefined}>
                <td className="col-id muted">{id}</td>
                <td>{box(row, r, 0, "Risk event", id, { placeholder: r === 0 ? "e.g. Contaminated material found" : undefined })}</td>
                <td>{box(row, r, 1, "Cause / description", id)}</td>
                <td className="num">{box(row, r, 2, "Chance (%)", id, { numeric: true, placeholder: r === 0 ? "30" : undefined })}</td>
                <td className="col-dist">
                  <select aria-label={`Impact distribution, ${id}`} title={DISTRIBUTIONS[row.dist].hint} value={row.dist} onChange={(e) => chooseDist(r, e.target.value as DistId)}>
                    {IMPACT_GROUPS.map(([group, list]) => (
                      <optgroup key={group} label={group}>
                        {list.map((d) => (
                          <option key={d} value={d} title={DISTRIBUTIONS[d].hint}>{DISTRIBUTIONS[d].label}</option>
                        ))}
                      </optgroup>
                    ))}
                  </select>
                </td>
                <td className="values" colSpan={3}>
                  <div className="value-grid" style={{ gridTemplateColumns: `repeat(${labels.length}, minmax(0, 1fr))` }}>
                    {labels.map((label, i) => (
                      <label className="value" key={label}>
                        {captions && <span className="value-label" title={label}>{label}</span>}
                        {box(row, r, 3 + i, label, id, { numeric: true, tidy: true })}
                      </label>
                    ))}
                  </div>
                </td>
                <td className="col-extra">
                  {/* Who carries the risk; a shared risk also says how much of it the agency keeps. */}
                  <div className="alloc">
                    <select aria-label={`Allocation, ${id}`} value={row.allocation} onChange={(e) => change(r, (x) => ({ ...x, allocation: e.target.value as RiskEvent["allocation"] }))}>
                      {ALLOCATIONS.map(([value, label]) => (
                        <option key={value} value={value}>{label}</option>
                      ))}
                    </select>
                    {row.allocation === "shared" && (
                      <>
                        <input aria-label={`Retained (%), ${id}`} inputMode="decimal" placeholder="%" value={row.retained} onChange={(e) => change(r, (x) => ({ ...x, retained: e.target.value }))} />
                        <span className="muted small">% retained</span>
                      </>
                    )}
                  </div>
                </td>
                <td className="num col-result">
                  {s.kind === "ok" && money(s.mean)}
                  {s.kind === "off" && <><span className="tag">0% chance</span> 0</>}
                  {s.kind === "problem" && <span className="error-text small">{s.message}</span>}
                </td>
                <td className="col-del">
                  <button className="icon-btn" title={`Delete ${id}`} aria-label={`Delete ${id}`} onClick={() => onChange(rows.filter((_, i) => i !== r))}>
                    <svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" aria-hidden>
                      <path d="M6 6l12 12M18 6L6 18" />
                    </svg>
                  </button>
                </td>
              </tr>
            );
          })}
        </tbody>
        <tfoot>
          <tr>
            <td />
            <td>Total</td>
            <td colSpan={7} />
            <td className="num">{money(expected)}</td>
            <td />
          </tr>
        </tfoot>
      </table>
      <button className="link add-row" onClick={() => { focusNext.current = `${rows.length},0`; onChange([...rows, blankRisk()]); }}>
        + Add a risk event
      </button>
    </div>
  );
}

// ---------------------------------------------------------------------------
// Correlation matrix
// ---------------------------------------------------------------------------
const validCorrelation = (text: string) => {
  const x = parseAmount(text);
  return x === null || (!Number.isNaN(x) && x >= -1 && x <= 1);
};

/**
 * Every simulated risk against every other. The half above the diagonal is typed
 * into; the half below mirrors it, because a correlation is the same both ways round.
 */
export function CorrelationMatrix({ project, onChange }: { project: Project; onChange: (correlations: Correlations) => void }) {
  // IDs follow the table above (R01, R02, ...). Rows that aren't simulated (blank, incomplete or 0%) aren't shown.
  const risks = project.risks
    .map((row, i) => ({ id: row.id, label: `R${String(i + 1).padStart(2, "0")}`, name: row.name.trim() || `Risk ${i + 1}`, ok: riskState(row).kind === "ok" }))
    .filter((r) => r.ok);
  const shown = new Set(risks.map((r) => r.id));
  const filled = Object.entries(project.correlations).filter(([key, v]) => v.trim() !== "" && key.split("|").every((id) => shown.has(id))).length;

  const set = (a: string, b: string, text: string) => {
    const next = { ...project.correlations };
    if (text.trim() === "") delete next[pairKey(a, b)];
    else next[pairKey(a, b)] = text;
    onChange(next);
  };

  if (risks.length < 2) return <p className="muted matrix-intro">Add at least two risk events to set correlations between them.</p>;
  return (
    <div className="matrix">
      <p className="muted matrix-intro">
        Risks are simulated independently unless you say otherwise. Where two risks tend to happen together (the same cause, the same supplier, the
        weather), type a correlation where their row and column cross: 0 or blank is independent, 1 is always together, −1 is one or the other. Without
        any, P80 and P90 are often too low.
      </p>
      <div className="matrix-legend small" aria-hidden>
        <span><i className="key key-enter" /> Type in these cells</span>
        <span><i className="key key-mirror" /> Filled in for you (a copy of the top half)</span>
      </div>
      <div className="matrix-wrap">
        <table className="matrix-table">
          <caption className="sr-only">Correlation matrix: each risk against every other</caption>
          <thead>
            <tr>
              <td />
              {risks.map((c) => (
                <th key={c.id} scope="col" title={c.name}>{c.label}</th>
              ))}
            </tr>
          </thead>
          <tbody>
            {risks.map((r, i) => (
              <tr key={r.id}>
                <th scope="row" title={r.name}>
                  <span className="muted">{r.label}</span> {r.name}
                </th>
                {risks.map((c, j) => {
                  const text = project.correlations[pairKey(r.id, c.id)] ?? "";
                  if (i === j) return <td key={c.id} className="diag" title="A risk with itself is always 1">1</td>;
                  if (j < i) return <td key={c.id} className="mirror" title={`Copied from ${c.label} and ${r.label} in the top half`}>{text.trim()}</td>;
                  return (
                    <td key={c.id} className="enter">
                      <input
                        className={validCorrelation(text) ? undefined : "bad"}
                        aria-label={`Correlation between ${r.name} and ${c.name}`}
                        aria-invalid={!validCorrelation(text)}
                        title={`${r.name} and ${c.name}`}
                        inputMode="decimal"
                        value={text}
                        onChange={(e) => set(r.id, c.id, e.target.value)}
                      />
                    </td>
                  );
                })}
              </tr>
            ))}
          </tbody>
        </table>
      </div>
      <div className="matrix-foot">
        <span className="muted small">
          {filled ? `${filled} pair${filled === 1 ? "" : "s"} correlated.` : "No correlations yet."} Each pair is entered once, in the yellow cells above the diagonal. Values
          are rank correlations from −1 to 1.
        </span>
        {filled > 0 && <button className="link small" onClick={() => onChange({})}>Clear all</button>}
      </div>
    </div>
  );
}
