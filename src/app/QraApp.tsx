/**
 * QRA (quantitative risk analysis) as a web app: the risk register is typed into a
 * table, the simulation runs in the browser, and nothing needs Excel or a server.
 */
import { useEffect, useMemo, useRef, useState } from "react";
import { ITERATION_CHOICES, type RunFailure, type RunResult } from "../shared/risk";
import { RunBox, type Prefs } from "../ui/RunBox";
import { ThemeToggle } from "../ui/ThemeToggle";
import { runSimulation } from "./engineClient";
import { CorrelationMatrix, RiskTable, money } from "./Estimate";
import { excelFile, openExcel } from "./excelFile";
import { chooseExcelFile, fileStem, pickFile, resultsRows } from "./files";
import { buildModel, emptyProject, exampleProject, expectedByOutput, reviveProject, riskState, summarise, type Project } from "./model";
import { QraResults } from "./QraResults";

type Tab = "estimate" | "results";

const PROJECT_KEY = "qra-web-project";
const SETTINGS_KEY = "qra-web-run-settings";
const EXAMPLE_NAME = exampleProject().name;
const query = new URLSearchParams(location.search);
/** ?demo opens the example and runs it straight away (for checking the page; nothing is saved). */
const DEMO = query.has("demo");

function loadProject(): Project {
  if (DEMO) return exampleProject();
  try {
    const saved = reviveProject(JSON.parse(localStorage.getItem(PROJECT_KEY) ?? "null"));
    if (saved) return saved;
  } catch {
    // Unreadable storage: start from the example.
  }
  return exampleProject();
}

function loadPrefs(): Prefs {
  const fallback: Prefs = { iterations: 10000, sampling: "lhs", seed: 42, autoStop: false };
  try {
    const p = JSON.parse(localStorage.getItem(SETTINGS_KEY) ?? "{}");
    return {
      iterations: ITERATION_CHOICES.includes(p.iterations) ? p.iterations : fallback.iterations,
      sampling: p.sampling === "mc" ? "mc" : "lhs",
      seed: Number.isInteger(p.seed) ? p.seed : fallback.seed,
      autoStop: p.autoStop === true,
    };
  } catch {
    return fallback;
  }
}

/** Whether the register holds anything the user would mind losing. */
const hasWork = (p: Project) => p.name !== EXAMPLE_NAME && p.risks.some((r) => riskState(r).kind !== "blank");

export function QraApp() {
  const [project, setProject] = useState<Project>(loadProject);
  const [prefs, setPrefs] = useState<Prefs>(loadPrefs);
  const [tab, setTab] = useState<Tab>("estimate");
  const [running, setRunning] = useState(false);
  const [result, setResult] = useState<RunResult | null>(null);
  /** The model the shown results were run on, to tell when they're out of date. */
  const [ranKey, setRanKey] = useState<string | null>(null);
  const [failure, setFailure] = useState<RunFailure | null>(null);
  const [notice, setNotice] = useState<{ ok: boolean; text: string } | null>(null);

  // Kept in this browser as you type; Save writes a file you can keep or send.
  useEffect(() => {
    if (DEMO) return;
    const t = setTimeout(() => {
      try {
        localStorage.setItem(PROJECT_KEY, JSON.stringify(project));
      } catch {
        // Storage full or blocked: the Save button still works.
      }
    }, 300);
    return () => clearTimeout(t);
  }, [project]);
  useEffect(() => {
    try {
      localStorage.setItem(SETTINGS_KEY, JSON.stringify(prefs));
    } catch {
      // Not essential.
    }
  }, [prefs]);
  useEffect(() => {
    document.title = project.name.trim() ? `${project.name.trim()} · QRA` : "QRA: risk analysis";
  }, [project.name]);

  const built = useMemo(() => buildModel(project), [project]);
  const modelKey = useMemo(() => JSON.stringify(built.snapshot), [built]);
  const totals = useMemo(() => summarise(project), [project]);
  const stale = result !== null && ranKey !== modelKey;

  const run = async () => {
    if (built.problems.length) return;
    setRunning(true);
    setFailure(null);
    const r = await runSimulation(built.snapshot, prefs);
    if (r.ok) {
      setResult(r);
      setRanKey(modelKey);
      setTab("results");
      window.scrollTo(0, 0);
    } else {
      setFailure(r);
      setTab("estimate");
    }
    setRunning(false);
  };

  const demoRan = useRef(false);
  useEffect(() => {
    if (DEMO && !demoRan.current) {
      demoRan.current = true;
      run();
    }
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, []);

  /** Swaps in another register; the old results no longer apply. */
  const replaceProject = (next: Project, text: string) => {
    setProject(next);
    setResult(null);
    setRanKey(null);
    setFailure(null);
    setTab("estimate");
    setNotice({ ok: true, text });
  };
  const okToReplace = () => !hasWork(project) || window.confirm("Replace the risk register that's open? Save it first if you want to keep it.");

  const startBlank = () => okToReplace() && replaceProject(emptyProject(), "Started a blank risk register.");
  const loadExample = () => okToReplace() && replaceProject(exampleProject(), "Loaded the example risk register.");
  const open = async () => {
    const file = await pickFile(".xlsx,.xlsm");
    if (!file || !okToReplace()) return;
    setNotice({ ok: true, text: `Reading ${file.name}…` });
    try {
      const found = await openExcel(file);
      replaceProject(
        { version: 1, name: found.name || file.name.replace(/\.[^.]+$/, ""), risks: found.risks, correlations: found.correlations, budget: found.budget },
        `Opened ${file.name}: ${found.summary}. Check the rows, then run.`,
      );
    } catch (err) {
      setNotice({ ok: false, text: err instanceof Error ? err.message : String(err) });
    }
  };
  /** Where a file went, for the confirmation message. */
  const placed = (name: string, where: "chosen" | "downloads") => (where === "chosen" ? name : `${name} in your downloads`);
  /** Saves the register as an Excel file under a name the user chooses, with the results when they're up to date. */
  const save = async () => {
    const target = await chooseExcelFile(`${fileStem(project)}.xlsx`);
    if (!target) return;
    setNotice({ ok: true, text: "Preparing the Excel file…" });
    try {
      const results = result && !stale ? resultsRows(project, result, expectedByOutput(totals)) : undefined;
      await target.write(await excelFile(project, results));
      setNotice({ ok: true, text: `Saved as ${placed(target.name, target.where)}${results ? ", with a Results sheet" : ""}. You can edit it in Excel and bring it back with Open.` });
    } catch (err) {
      setNotice({ ok: false, text: `The file couldn't be saved: ${err instanceof Error ? err.message : String(err)}` });
    }
  };
  /** A blank workbook to fill in in Excel, under a name the user chooses. */
  const template = async () => {
    const target = await chooseExcelFile("QRA risk register template.xlsx");
    if (!target) return;
    try {
      await target.write(await excelFile(emptyProject()));
      setNotice({ ok: true, text: `Template saved as ${placed(target.name, target.where)}. Fill in its Risk Register sheet in Excel, save it, then use Open here.` });
    } catch (err) {
      setNotice({ ok: false, text: `The template couldn't be made: ${err instanceof Error ? err.message : String(err)}` });
    }
  };

  const more = built.problems.length - 3;
  const hint = built.problems.slice(0, 3).join(" ") + (more > 0 ? ` (and ${more} more)` : "");

  return (
    <div className="qra-app">
      <header className="qra-header no-print">
        <div className="qra-brand">
          <span className="qra-mark" aria-hidden>Q</span>
          <div className="qra-title">
            <h1>QRA</h1>
            <span className="muted small">Quantitative risk analysis</span>
          </div>
        </div>
        <input
          className="project-name"
          aria-label="Project name"
          placeholder="Project name"
          value={project.name}
          onChange={(e) => setProject({ ...project, name: e.target.value })}
        />
        <div className="qra-actions">
          <button className="secondary" onClick={startBlank}>New</button>
          <button className="secondary" onClick={open} title="Open a risk register saved as an Excel file (.xlsx)">Open</button>
          <button className="secondary" onClick={save} title="Save the risk register as an Excel file (.xlsx); you choose its name">Save</button>
          <button className="secondary" onClick={template} title="Create a blank Excel file to fill in, then bring back with Open; you choose its name">Template</button>
          <ThemeToggle />
        </div>
      </header>

      <nav className="tabs qra-tabs no-print" role="tablist">
        {([["estimate", "Risk register"], ["results", "Results"]] as [Tab, string][]).map(([id, label]) => (
          <button key={id} role="tab" aria-selected={tab === id} className={tab === id ? "tab active" : "tab"} onClick={() => setTab(id)}>
            {label}
            {id === "results" && stale && <span className="tab-dot" title="Out of date: the risk register has changed since this run" />}
          </button>
        ))}
      </nav>

      <main className="qra-main">
        {notice && (
          <p className={`qra-notice no-print ${notice.ok ? "notice-ok" : "notice-error"}`} role="status">
            <span>{notice.text}</span>
            <button className="link small" onClick={() => setNotice(null)}>Dismiss</button>
          </p>
        )}

        {tab === "estimate" && (
          <div className="estimate">
            {project.name === EXAMPLE_NAME && (
              <p className="qra-notice">
                <span>This is an example risk register. Change the rows to your own, open an Excel file, or start with a blank one.</span>
                <button className="link small" onClick={startBlank}>Start blank</button>
              </p>
            )}

            <div className="tiles summary-tiles">
              <div className="tile">
                <span className="tile-label">Expected value</span>
                <span className="tile-value">{money(totals.expected)}</span>
                <span className="tile-note">Chance × average impact, added up ({totals.count} risk event{totals.count === 1 ? "" : "s"})</span>
              </div>
              <div className="tile">
                <span className="tile-label">Retained</span>
                <span className="tile-value">{money(totals.retained)}</span>
                <span className="tile-note">Expected value the agency keeps</span>
              </div>
              <div className="tile">
                <span className="tile-label">Transferred</span>
                <span className="tile-value">{money(totals.transferred)}</span>
                <span className="tile-note">Expected value passed to the private partner</span>
              </div>
            </div>

            <section className="card">
              <h3>1. Risk events</h3>
              <p className="muted card-intro">
                Things that may or may not happen, such as a delay or a claim: the chance it happens, and what it costs if it does. The impact is
                PERT unless you choose another distribution, with a minimum, most likely and maximum (the same value in all three is a fixed impact). Allocation says who carries it: retained by the agency, transferred to the
                private partner, or shared, with the % the agency retains. You can paste rows copied from Excel.
              </p>
              <RiskTable rows={project.risks} onChange={(risks) => setProject({ ...project, risks })} />
            </section>

            <section className="card">
              <h3>2. Correlation matrix <span className="muted optional">optional</span></h3>
              <CorrelationMatrix project={project} onChange={(correlations) => setProject({ ...project, correlations })} />
            </section>

            <section className="card run-card">
              <h3>3. Run the simulation</h3>
              <RunBox prefs={prefs} setPrefs={setPrefs} running={running} canRun={built.problems.length === 0} hint={hint} onRun={run} failure={failure} />
            </section>

            <p className="muted small foot">
              Your risk register is kept in this browser as you type. Use Save for an Excel file you can keep, edit, move to another computer or send to
              someone.{" "}
              <button className="link small" onClick={loadExample}>Load the example</button>
            </p>
          </div>
        )}

        {tab === "results" &&
          (result ? (
            <QraResults
              project={project}
              result={result}
              expected={expectedByOutput(totals)}
              stale={stale}
              running={running}
              onRerun={run}
              onBudget={(budget) => setProject({ ...project, budget })}
            />
          ) : (
            <div className="qra-empty">
              <p className="muted">No results yet. Fill in the risk register, then run the simulation.</p>
              <button className="primary" disabled={running || built.problems.length > 0} onClick={run}>{running ? "Running…" : "Run simulation"}</button>
              {built.problems.length > 0 && <span className="muted small">{hint}</span>}
            </div>
          ))}
      </main>
    </div>
  );
}
