/**
 * The simulation work itself, shared by the web worker and the same-page fallback.
 * It calls the engine directly: there is no server behind the page.
 */
import { getIterations, simulate } from "../engine/engine";
import { MAX_ITERATIONS, type ModelSnapshot, type RunFailure, type RunResult, type RunSettings } from "../shared/risk";

export function run(snapshot: ModelSnapshot, settings: RunSettings): RunResult | RunFailure {
  const iterations = Math.floor(Number(settings.iterations));
  const seed = Math.floor(Number(settings.seed));
  if (!(iterations >= 100 && iterations <= MAX_ITERATIONS)) {
    return { ok: false, error: `Iterations must be a whole number from 100 to ${MAX_ITERATIONS.toLocaleString("en-US")}.` };
  }
  if (!(seed >= 0 && seed <= 2 ** 31 - 1)) return { ok: false, error: "Seed must be a whole number from 0 to 2,147,483,647." };
  try {
    return simulate(snapshot, { iterations, seed, sampling: settings.sampling === "mc" ? "mc" : "lhs", autoStop: settings.autoStop === true });
  } catch (err) {
    return { ok: false, error: `The simulation failed: ${err instanceof Error ? err.message : String(err)}` };
  }
}

const csvCell = (s: string) => (/[",\r\n]/.test(s) ? `"${s.replace(/"/g, '""')}"` : s);

/** Every iteration of a recent run as CSV (one row per iteration), or null when the run is no longer kept. */
export function iterationsCsv(runId: string): Blob | null {
  const PAGE = 2000;
  const first = getIterations(runId, 0, PAGE);
  if (!first) return null;
  const parts: string[] = [`${["Iteration", ...first.columns].map(csvCell).join(",")}\r\n`];
  for (let offset = 0; offset < first.total; offset += PAGE) {
    const page = offset === 0 ? first : getIterations(runId, offset, PAGE)!;
    parts.push(page.rows.map((row, i) => `${offset + i + 1},${row.map((x) => (x === null ? "" : String(x))).join(",")}\r\n`).join(""));
  }
  // The BOM makes Excel read the names as UTF-8.
  return new Blob(["﻿", ...parts], { type: "text/csv;charset=utf-8" });
}
