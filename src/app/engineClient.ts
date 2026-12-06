/**
 * Runs simulations for the page. A web worker does the work when the browser
 * allows one; when it doesn't (a page opened straight from a file, in Chrome and
 * Edge), the same code runs on the page itself after the "Running…" state has
 * been painted.
 */
import type { ModelSnapshot, RunFailure, RunResult, RunSettings } from "../shared/risk";
import { iterationsCsv, run } from "./core";
import type { Request } from "./worker";

type Pending = { resolve: (value: unknown) => void; reject: (err: Error) => void; fallback: () => unknown };

let worker: Worker | null | undefined; // undefined: not tried yet; null: not available
let nextId = 1;
const pending = new Map<number, Pending>();

/** Lets the browser paint before a long calculation on the page itself. */
const afterPaint = () => new Promise<void>((done) => requestAnimationFrame(() => setTimeout(done, 0)));

function giveUpOnWorker() {
  worker?.terminate();
  worker = null;
  // Anything waiting on the worker is done on the page instead.
  for (const [id, p] of [...pending]) {
    pending.delete(id);
    afterPaint().then(() => {
      try {
        p.resolve(p.fallback());
      } catch (err) {
        p.reject(err instanceof Error ? err : new Error(String(err)));
      }
    });
  }
}

function getWorker(): Worker | null {
  if (worker !== undefined) return worker;
  try {
    worker = new Worker(new URL("./worker.ts", import.meta.url));
    worker.onmessage = (e: MessageEvent<{ id: number; value?: unknown; error?: string }>) => {
      const p = pending.get(e.data.id);
      if (!p) return;
      pending.delete(e.data.id);
      if (e.data.error !== undefined) p.reject(new Error(e.data.error));
      else p.resolve(e.data.value);
    };
    worker.onerror = (e) => {
      e.preventDefault();
      giveUpOnWorker();
    };
  } catch {
    worker = null;
  }
  return worker;
}

// Distributive, so each request keeps its own fields.
type Body = Request extends infer R ? (R extends { id: number } ? Omit<R, "id"> : never) : never;

function call<T>(request: Body, fallback: () => T): Promise<T> {
  const w = getWorker();
  if (!w) return afterPaint().then(fallback);
  return new Promise<T>((resolve, reject) => {
    const id = nextId++;
    pending.set(id, { resolve: resolve as (value: unknown) => void, reject, fallback });
    w.postMessage({ id, ...request });
  });
}

export async function runSimulation(snapshot: ModelSnapshot, settings: RunSettings): Promise<RunResult | RunFailure> {
  try {
    return await call({ type: "run", snapshot, settings }, () => run(snapshot, settings));
  } catch (err) {
    return { ok: false, error: `The simulation failed: ${err instanceof Error ? err.message : String(err)}` };
  }
}

/** Every iteration of a run as a CSV file, or null when that run is no longer kept (only the last three are). */
export function downloadableIterations(runId: string): Promise<Blob | null> {
  return call({ type: "iterations", runId }, () => iterationsCsv(runId));
}
