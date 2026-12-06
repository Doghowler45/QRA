/** The risk register table and the correlation matrix. */
import { useEffect, useRef, type ClipboardEvent, type KeyboardEvent, type ReactNode } from "react";
import { ALLOCATIONS, SHAPES, blankRisk, pairKey, parseAmount, riskState, tidyAmount, type Correlations, type Project, type RiskEvent, type RowState, type Shape } from "./model";

/** Whole amounts with thousands separators; small values keep a few digits. */
export function money(x: number): string {
  if (!Number.isFinite(x)) return "–";
  const a = Math.abs(x);
  return a >= 1000 ? Math.round(x).toLocaleString("en-US") : Number(x.toPrecision(4)).toLocaleString("en-US");
}

interface Column<T> {
  key: keyof T & string;
  label: string;
  numeric?: boolean;
  placeholder?: string;
  /** Tidy what was typed when the box is left (thousands separators). */
  tidy?: boolean;
}

type Row = { id: string; shape: Shape } & Record<string, string>;

function ItemTable<T extends Row>({
  caption, prefix, rows, columns, stateOf, blank, onChange, addLabel, resultLabel, footer, extra,
}: {
  caption: string;
  prefix: string;
  rows: T[];
  columns: Column<T>[];
  stateOf: (row: T) => RowState;
  blank: () => T;
  onChange: (rows: T[]) => void;
  addLabel: string;
  resultLabel: string;
  /** Totals under the number columns, by column key, plus "result". */
  footer: Record<string, string>;
  /** A column with its own controls, after Shape. `set` changes one field of the row. */
  extra: { label: string; render: (row: T, id: string, set: (key: string, value: string) => void) => ReactNode };
}) {
  const table = useRef<HTMLTableElement>(null);
  /** A cell to focus once a row added by Enter or paste exists. */
  const focusNext = useRef<string | null>(null);
  useEffect(() => {
    if (!focusNext.current) return;
    table.current?.querySelector<HTMLInputElement>(`[data-cell="${focusNext.current}"]`)?.focus();
    focusNext.current = null;
  });

  const setCell = (r: number, key: string, value: string) => onChange(rows.map((row, i) => (i === r ? { ...row, [key]: value } : row)));

  /** A block copied from Excel (tabs and line breaks) fills cells across and down from the one pasted into. */
  const onPaste = (e: ClipboardEvent<HTMLInputElement>, r: number, c: number) => {
    const text = e.clipboardData.getData("text/plain");
    const lines = text.replace(/\r?\n$/, "").split(/\r?\n/);
    if (lines.length < 2 && !text.includes("\t")) return; // a single value: paste as usual
    e.preventDefault();
    const next = rows.slice();
    lines.forEach((line, i) => {
      const target = { ...(next[r + i] ?? blank()) } as Record<string, string>;
      line.split("\t").forEach((value, j) => {
        const col = columns[c + j];
        if (!col) return;
        const typed = col.numeric ? value.trim().replace(/%$/, "") : value.trim();
        target[col.key] = col.tidy ? tidyAmount(typed) : typed;
      });
      next[r + i] = target as T;
    });
    onChange(next);
  };

  /** Enter moves down the column, adding a row at the end. */
  const onKeyDown = (e: KeyboardEvent<HTMLInputElement>, r: number, c: number) => {
    if (e.key !== "Enter") return;
    e.preventDefault();
    focusNext.current = `${r + 1},${c}`;
    if (r + 1 >= rows.length) onChange([...rows, blank()]);
    else table.current?.querySelector<HTMLInputElement>(`[data-cell="${r + 1},${c}"]`)?.focus();
  };

  const tidy = (r: number, col: Column<T>) => {
    if (!col.tidy) return;
    const shown = tidyAmount(rows[r][col.key]);
    if (shown !== rows[r][col.key]) setCell(r, col.key, shown);
  };

  return (
    <div className="table-wrap">
      <table className="est-table" ref={table}>
        <caption className="sr-only">{caption}</caption>
        <thead>
          <tr>
            <th className="col-id">ID</th>
            {columns.map((col) => (
              <th key={col.key} className={col.numeric ? `num col-${col.key}` : `col-${col.key}`}>{col.label}</th>
            ))}
            <th className="col-shape">Shape</th>
            <th className="col-extra">{extra.label}</th>
            <th className="num col-result">{resultLabel}</th>
            <th className="col-del" />
          </tr>
        </thead>
        <tbody>
          {rows.map((row, r) => {
            const s = stateOf(row);
            const id = `${prefix}${String(r + 1).padStart(2, "0")}`;
            return (
              <tr key={row.id} className={s.kind === "problem" ? "has-problem" : undefined}>
                <td className="col-id muted">{id}</td>
                {columns.map((col, c) => (
                  <td key={col.key} className={col.numeric ? "num" : undefined}>
                    <input
                      data-cell={`${r},${c}`}
                      aria-label={`${col.label}, ${id}`}
                      inputMode={col.numeric ? "decimal" : undefined}
                      placeholder={r === 0 ? col.placeholder : undefined}
                      value={row[col.key]}
                      onChange={(e) => setCell(r, col.key, e.target.value)}
                      onBlur={() => tidy(r, col)}
                      onPaste={(e) => onPaste(e, r, c)}
                      onKeyDown={(e) => onKeyDown(e, r, c)}
                    />
                  </td>
                ))}
                <td className="col-shape">
                  <select aria-label={`Shape, ${id}`} value={row.shape} onChange={(e) => setCell(r, "shape", e.target.value)}>
                    {SHAPES.map(([value, label]) => (
                      <option key={value} value={value}>{label}</option>
                    ))}
                  </select>
                </td>
                <td className="col-extra">{extra.render(row, id, (key, value) => setCell(r, key, value))}</td>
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
            {columns.map((col, c) => (
              <td key={col.key} className={col.numeric ? "num" : undefined}>{c === 0 ? "Total" : footer[col.key] ?? ""}</td>
            ))}
            <td />
            <td />
            <td className="num">{footer.result}</td>
            <td />
          </tr>
        </tfoot>
      </table>
      <button className="link add-row" onClick={() => { focusNext.current = `${rows.length},0`; onChange([...rows, blank()]); }}>
        + {addLabel}
      </button>
    </div>
  );
}

export function RiskTable({ rows, onChange }: { rows: RiskEvent[]; onChange: (rows: RiskEvent[]) => void }) {
  const expected = rows.reduce((t, r) => {
    const s = riskState(r);
    return s.kind === "ok" ? t + s.mean : t;
  }, 0);
  return (
    <ItemTable<RiskEvent & Row>
      caption="Risk events"
      prefix="R"
      rows={rows as (RiskEvent & Row)[]}
      columns={[
        { key: "name", label: "Risk event", placeholder: "e.g. Contaminated material found" },
        { key: "notes", label: "Cause / description" },
        { key: "chance", label: "Chance (%)", numeric: true, placeholder: "30" },
        { key: "min", label: "Min impact", numeric: true, tidy: true },
        { key: "likely", label: "Most likely", numeric: true, tidy: true },
        { key: "max", label: "Max impact", numeric: true, tidy: true },
      ]}
      stateOf={riskState}
      blank={blankRisk as () => RiskEvent & Row}
      onChange={onChange}
      addLabel="Add a risk event"
      resultLabel="Expected value"
      footer={{ result: money(expected) }}
      extra={{
        label: "Allocation",
        // Who carries the risk; a shared risk also says how much of it the agency keeps.
        render: (row, id, set) => (
          <div className="alloc">
            <select aria-label={`Allocation, ${id}`} value={row.allocation} onChange={(e) => set("allocation", e.target.value)}>
              {ALLOCATIONS.map(([value, label]) => (
                <option key={value} value={value}>{label}</option>
              ))}
            </select>
            {row.allocation === "shared" && (
              <>
                <input aria-label={`Retained (%), ${id}`} inputMode="decimal" placeholder="%" value={row.retained} onChange={(e) => set("retained", e.target.value)} />
                <span className="muted small">% retained</span>
              </>
            )}
          </div>
        ),
      }}
    />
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
