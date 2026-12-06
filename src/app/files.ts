/** Downloads and file picking for the QRA web app, and the results as rows (for the CSV and the saved workbook). */
import type { OutputResult, RunResult } from "../shared/risk";
import type { Project } from "./model";

export function download(filename: string, content: Blob) {
  const url = URL.createObjectURL(content);
  const a = document.createElement("a");
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 10_000);
}

/** A file name from the project's name. */
export const fileStem = (project: Project) => project.name.trim().replace(/[\\/:*?"<>|]+/g, " ").replace(/\s+/g, " ").trim().slice(0, 80) || "QRA";

/** Asks the user for a file; resolves with null if they cancel. */
export function pickFile(accept: string): Promise<File | null> {
  return new Promise((resolve) => {
    const input = document.createElement("input");
    input.type = "file";
    input.accept = accept;
    input.onchange = () => resolve(input.files?.[0] ?? null);
    input.addEventListener("cancel", () => resolve(null));
    input.click();
  });
}

const XLSX_TYPE = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";

export interface SaveTarget {
  /** The file's name as it will be saved. */
  name: string;
  /** "chosen": the user picked the folder in a Save dialog. "downloads": it goes to the browser's downloads. */
  where: "chosen" | "downloads";
  write(content: Blob): Promise<void>;
}

type SaveHandle = { name: string; createWritable(): Promise<{ write(data: Blob): Promise<void>; close(): Promise<void> }> };
type SavePicker = (options: { suggestedName: string; types: { description: string; accept: Record<string, string[]> }[] }) => Promise<SaveHandle>;

/**
 * Asks where to save an Excel file, with `suggested` as the name to start from.
 * Edge and Chrome show their Save dialog (name and folder). Browsers without one
 * ask for the name only, and the file goes to the downloads folder. Resolves
 * with null if the user cancels. Call it straight from the click, before any
 * slow work: browsers only allow the dialog right after a user action.
 */
export async function chooseExcelFile(suggested: string): Promise<SaveTarget | null> {
  const picker = (window as unknown as { showSaveFilePicker?: SavePicker }).showSaveFilePicker;
  if (typeof picker === "function") {
    try {
      const handle = await picker.call(window, { suggestedName: suggested, types: [{ description: "Excel workbook", accept: { [XLSX_TYPE]: [".xlsx"] } }] });
      return {
        name: handle.name,
        where: "chosen",
        write: async (content) => {
          const out = await handle.createWritable();
          await out.write(content);
          await out.close();
        },
      };
    } catch (err) {
      if (err instanceof DOMException && err.name === "AbortError") return null; // cancelled
      // Not allowed here (some embedded or locked-down browsers): ask for the name instead.
    }
  }
  const typed = window.prompt("Save as (file name):", suggested);
  if (typed === null) return null;
  const stem = typed.trim().replace(/\.xlsx$/i, "").replace(/[\\/:*?"<>|]+/g, " ").replace(/\s+/g, " ").trim().slice(0, 120);
  const name = `${stem || suggested.replace(/\.xlsx$/i, "")}.xlsx`;
  return { name, where: "downloads", write: async (content) => download(name, content) };
}

/** The percentiles shown in the statistics and written to the results files. */
export const PERCENTILES = [1, 5, 10, 25, 50, 70, 75, 80, 85, 90, 95, 99];

/**
 * A whole-number percentile of an output. The engine's summary has the common
 * ones; the rest (P70, P85) are read from its 201-point curve, which holds every
 * half percentile calculated the same way.
 */
export const percentile = (out: OutputResult, n: number): number => out.stats.percentiles[`p${n}`] ?? out.quantiles[n * 2];

export type ResultRow = (string | number)[];

/**
 * Every output's statistics (the total, and its retained and transferred parts when the
 * risks are split), then the total's drivers and what each risk took. A row with one cell
 * is a heading. `expected` is the expected value behind each output, by its name.
 */
export function resultsRows(project: Project, result: RunResult, expected: Record<string, number>): ResultRow[] {
  const rows: ResultRow[] = [];
  const s = result.settings;
  const outs = result.outputs;
  const total = outs[0];
  rows.push(["Run"]);
  rows.push(["Project", project.name], ["Iterations", s.iterations], ["Sampling", s.sampling === "lhs" ? "Latin Hypercube" : "Monte Carlo"], ["Seed", s.seed], []);

  rows.push(["Results"]);
  rows.push(["Statistic", ...outs.map((o) => o.name)]);
  rows.push(["Expected value (chance x average impact, added up)", ...outs.map((o) => expected[o.name] ?? "")]);
  rows.push(["Mean (simulated)", ...outs.map((o) => o.stats.mean)]);
  rows.push(["Standard deviation", ...outs.map((o) => o.stats.sd)]);
  rows.push(["Minimum", ...outs.map((o) => o.stats.min)]);
  for (const n of PERCENTILES) rows.push([`P${n}`, ...outs.map((o) => percentile(o, n))]);
  rows.push(["Maximum", ...outs.map((o) => o.stats.max)]);
  rows.push(["Skewness", ...outs.map((o) => o.stats.skewness)]);
  rows.push(["Kurtosis", ...outs.map((o) => o.stats.kurtosis)], []);

  rows.push([`What drives ${total.name}`]);
  rows.push(["Risk", "Rank correlation", "Share of variance"]);
  for (const d of total.sensitivity) rows.push([d.name, d.correlation, d.share]);
  rows.push([]);

  rows.push(["Risks as sampled"]);
  rows.push(["Risk", "Mean", "P10", "P50", "P90", "Happened in (share of iterations)"]);
  for (const i of result.inputs) {
    if (i.sampled) rows.push([i.name, i.sampled.mean, i.sampled.p10, i.sampled.p50, i.sampled.p90, i.sampled.occurred ?? ""]);
  }
  rows.push([]);

  rows.push([`Cumulative probability: ${total.name}`]);
  rows.push(["Chance of being at or below", "Value"]);
  total.quantiles.forEach((q, i) => i % 10 === 0 && rows.push([`${i / 2}%`, q]));
  return rows;
}

const csvCell = (x: string | number) => {
  const s = typeof x === "number" ? (Number.isFinite(x) ? String(x) : "") : x;
  return /[",\r\n]/.test(s) ? `"${s.replace(/"/g, '""')}"` : s;
};

/** The results as a CSV file. The BOM makes Excel read the names as UTF-8. */
export const resultsCsv = (project: Project, result: RunResult, expected: Record<string, number>) =>
  new Blob(["﻿", resultsRows(project, result, expected).map((r) => r.map(csvCell).join(",")).join("\r\n"), "\r\n"], { type: "text/csv;charset=utf-8" });
