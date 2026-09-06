import { WorkbookRuntime as RuntimeImplementation, type WorkbookRuntimeOptions, type WorkbookLoadOptions, type WorkbookCommit, type WorkbookCommandOutcome } from "./WorkbookRuntime";
import type { CommandRejection } from "./command-rejection";
import type { WorkbookCommand } from "./commands";
import type { WorkbookSnapshot } from "./create-workbook-snapshot";
import type { ReversibleChange } from "./internal/version-store";

/** Public authority over one workbook. All reads are retained snapshots and all
 * writes are semantic commands or exact restoration of an opaque history token. */
export interface WorkbookRuntime {
  snapshot(): WorkbookSnapshot;
  execute(command: WorkbookCommand): Promise<WorkbookCommandOutcome>;
  restore(change: ReversibleChange, direction: "undo" | "redo"): Promise<WorkbookCommandOutcome>;
  subscribe(listener: (commit: WorkbookCommit) => void): () => void;
}

/** Development replacement API; full legacy feature/adapter parity is still in
 * progress. The implementation class and inspection methods never escape. */
export function createWorkbookRuntime(options: WorkbookRuntimeOptions, onListenerError: (error: unknown) => void): WorkbookRuntime {
  if (typeof onListenerError !== "function") throw new TypeError("Expected an observer error reporter.");
  const runtime = new RuntimeImplementation(options, onListenerError);
  return facade(runtime);
}

export type WorkbookLoadOutcome = {readonly status: "loaded"; readonly runtime: WorkbookRuntime} | CommandRejection;

/** Validate and reconstruct before creating a new runtime with local history.
 * Persisted data cannot choose host functions, limits, or observer callbacks. */
export function loadWorkbookRuntime(document: unknown, options: WorkbookLoadOptions,
  onListenerError: (error: unknown) => void): WorkbookLoadOutcome {
  if (typeof onListenerError !== "function") throw new TypeError("Expected an observer error reporter.");
  const loaded = RuntimeImplementation.fromDocument(document, options, onListenerError);
  return loaded.status === "rejected" ? Object.freeze(loaded) : Object.freeze({status: "loaded", runtime: facade(loaded.runtime)});
}

function facade(runtime: RuntimeImplementation): WorkbookRuntime {
  return Object.freeze({
    snapshot: () => runtime.snapshot(),
    execute: (command: WorkbookCommand) => runtime.execute(command),
    restore: (change: ReversibleChange, direction: "undo" | "redo") => runtime.restore(change, direction),
    subscribe: (listener: (commit: WorkbookCommit) => void) => {
      if (typeof listener !== "function") throw new TypeError("Expected a workbook commit listener.");
      return runtime.subscribe(listener);
    },
  });
}
