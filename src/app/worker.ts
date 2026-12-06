/** Runs simulations off the page's main thread, so the page stays responsive during a long run. */
import { iterationsCsv, run } from "./core";
import type { ModelSnapshot, RunSettings } from "../shared/risk";

export type Request =
  | { id: number; type: "run"; snapshot: ModelSnapshot; settings: RunSettings }
  | { id: number; type: "iterations"; runId: string };

const scope = self as unknown as { onmessage: ((e: MessageEvent<Request>) => void) | null; postMessage(message: unknown): void };

scope.onmessage = (e) => {
  const msg = e.data;
  try {
    scope.postMessage({ id: msg.id, value: msg.type === "run" ? run(msg.snapshot, msg.settings) : iterationsCsv(msg.runId) });
  } catch (err) {
    scope.postMessage({ id: msg.id, error: err instanceof Error ? err.message : String(err) });
  }
};
