import type {WorkbookOpenCheckpoints} from "./preparation-scheduler";
import type {WorkbookRowHeightResolver} from "./row-height-resolver";
import { WorkbookRuntime as RuntimeImplementation, type WorkbookRuntimeOptions, type WorkbookLoadOptions, type WorkbookCommit, type WorkbookCommandOutcome, type WorkbookCommandSubmission } from "./WorkbookRuntime";
import type { CommandRejection } from "./command-rejection";
import type { WorkbookCommand } from "./commands";
import type { WorkbookSnapshot } from "./create-workbook-snapshot";
import type { ReversibleChange } from "./internal/version-store";
import type {FormulaFunctionPack} from "@msheet/formula/function-pack";
import type {WorkbookFormulaFunctionPacks} from "./captured-formula-function-packs";
import type {WorkbookCellShiftQuery, WorkbookCellShiftAvailability} from "./cell-shift-availability";
import type {WorkbookLoadReport} from "./load-report";
import type {PreparedWorkbookLoad, WorkbookLoadMechanics, WorkbookLoadPreparationOutcome} from "./WorkbookRuntime";
export type {PreparedWorkbookLoad, WorkbookLoadMechanics, WorkbookLoadPreparationOutcome} from "./WorkbookRuntime";

/** Public authority over one workbook. All reads are retained snapshots and all
 * mutations are queued semantic operations or exact restoration of history. */
export interface WorkbookRuntime {
  snapshot(): WorkbookSnapshot;
  attachRowHeightResolver(resolver: WorkbookRowHeightResolver): () => void;
  refreshRowHeights(): WorkbookCommandSubmission;
  /** Combine existing exact capabilities; no workbook state is published. */
  composeHistory(steps: readonly {readonly change: ReversibleChange; readonly direction: "undo" | "redo"}[]): ReversibleChange | null;
  /** Read-only semantic preparation, shared per current version and query.
   * A successful check grants no publication authority; commands prepare afresh. */
  checkCellShift(query: WorkbookCellShiftQuery): Promise<WorkbookCellShiftAvailability>;
  execute(command: WorkbookCommand): Promise<WorkbookCommandOutcome>;
  /** Returns correlation identity before any publication. The identity grants
   * no mutation authority and survives private background re-preparation. */
  submit(command: WorkbookCommand): WorkbookCommandSubmission;
  restore(change: ReversibleChange, direction: "undo" | "redo"): Promise<WorkbookCommandOutcome>;
  restoreWithRowHeightRefresh(change: ReversibleChange, direction: "undo" | "redo"): Promise<WorkbookCommandOutcome>;
  subscribe(listener: (commit: WorkbookCommit) => void): () => void;
  pendingCommandCount(): number;
  subscribePendingCommands(listener: (count: number) => void): () => void;
  /** Cancel suspended commands atomically; committed history is unchanged. */
  cancelPendingCommands(): boolean;
  /** Trusted host extension installation. Recalculates atomically and returns
   * history that retains the previous environment as well as its results. */
  setFormulaFunctionPacks(packs: readonly FormulaFunctionPack[] | WorkbookFormulaFunctionPacks): Promise<WorkbookCommandOutcome>;
  /** Cancel outstanding work and end mutation authority; snapshots stay valid. */
  dispose(): void;
}

/** Development replacement API; full legacy feature/adapter parity is still in
 * progress. The implementation class and inspection methods never escape. */
export function createWorkbookRuntime(options: WorkbookRuntimeOptions, onListenerError: (error: unknown) => void): WorkbookRuntime {
  if (typeof onListenerError !== "function") throw new TypeError("Expected an observer error reporter.");
  const runtime = new RuntimeImplementation(options, onListenerError);
  return facade(runtime);
}

/** A loaded workbook comes with what recalculation found different from the saved
 * results (all zero for a strict load, and for an import, which is strict). */
export type WorkbookLoadOutcome = {readonly status: "loaded"; readonly runtime: WorkbookRuntime; readonly report: WorkbookLoadReport} | CommandRejection;

/** Validate and reconstruct before creating a new runtime with local history.
 * Persisted data cannot choose host functions, limits, or observer callbacks. */
export function loadWorkbookRuntime(document: unknown, options: WorkbookLoadOptions,
  onListenerError: (error: unknown) => void): WorkbookLoadOutcome {
  if (typeof onListenerError !== "function") throw new TypeError("Expected an observer error reporter.");
  const loaded = RuntimeImplementation.fromDocument(document, options, onListenerError);
  return loaded.status === "rejected" ? Object.freeze(loaded) : Object.freeze({status: "loaded", runtime: facade(loaded.runtime), report: loaded.report});
}

/** Validate a WorkbookDocument or discriminated WorkbookRecalculationInput and calculate once, retaining the sealed state for a later new
 * runtime. The host environment and limits are captured by this preparation. */
export function prepareWorkbookLoad(document: unknown, options: WorkbookLoadOptions): WorkbookLoadPreparationOutcome;
export function prepareWorkbookLoad(document: unknown, options: WorkbookLoadOptions, checkpoints: WorkbookOpenCheckpoints): Promise<WorkbookLoadPreparationOutcome>;
export function prepareWorkbookLoad(document: unknown, options: WorkbookLoadOptions, checkpoints?: WorkbookOpenCheckpoints) {
  return checkpoints ? RuntimeImplementation.prepareOpenLoad(document, options, checkpoints, false).then(Object.freeze)
    : Object.freeze(RuntimeImplementation.prepareLoad(document, options));
}

/** Calculate adapter-authored inputs and verify strict native reconstruction,
 * retaining the same one-use load capability and captured semantic settings. */
export function prepareWorkbookImportLoad(document: unknown, options: WorkbookLoadOptions): WorkbookLoadPreparationOutcome;
export function prepareWorkbookImportLoad(document: unknown, options: WorkbookLoadOptions, checkpoints: WorkbookOpenCheckpoints): Promise<WorkbookLoadPreparationOutcome>;
export function prepareWorkbookImportLoad(document: unknown, options: WorkbookLoadOptions, checkpoints?: WorkbookOpenCheckpoints) {
  return checkpoints ? RuntimeImplementation.prepareOpenLoad(document, options, checkpoints, true).then(Object.freeze)
    : Object.freeze(RuntimeImplementation.prepareImportLoad(document, options));
}

/** Materialize canonical data for serialization before transferring the load.
 * The returned document is not retained by the preparation. */
export function preparedWorkbookLoadDocument(prepared: PreparedWorkbookLoad) {
  return RuntimeImplementation.preparedLoadDocument(prepared);
}

/** Capture reusable canonical records without materializing cell arrays. The
 * reader remains pinned to this version if the load is subsequently adopted. */
export function preparedWorkbookLoadReader(prepared: PreparedWorkbookLoad) {
  return RuntimeImplementation.preparedLoadReader(prepared);
}

/** Consume a complete preparation into a new runtime with empty local history.
 * This accepts host mechanics only, never different semantic options or state. */
export function loadPreparedWorkbookRuntime(prepared: PreparedWorkbookLoad, mechanics: WorkbookLoadMechanics,
  onListenerError: (error: unknown) => void): WorkbookLoadOutcome {
  if (typeof onListenerError !== "function") throw new TypeError("Expected an observer error reporter.");
  const loaded = RuntimeImplementation.fromPreparedLoad(prepared, mechanics, onListenerError);
  return Object.freeze({status: "loaded", runtime: facade(loaded.runtime), report: loaded.report});
}

/** Cooperative form of loadWorkbookRuntime: the host `preparationScheduler`
 * runs between bounded steps. cancel() settles the result with a
 * `loadCancelled` rejection and no runtime is ever created. */
export function startLoadWorkbookRuntime(document: unknown, options: WorkbookLoadOptions,
  onListenerError: (error: unknown) => void) {
  if (typeof onListenerError !== "function") throw new TypeError("Expected an observer error reporter.");
  const load = RuntimeImplementation.startFromDocument(document, options, onListenerError);
  return Object.freeze({cancel: load.cancel, result: load.result.then((loaded): WorkbookLoadOutcome =>
    loaded.status === "rejected" ? Object.freeze(loaded) : Object.freeze({status: "loaded", runtime: facade(loaded.runtime), report: loaded.report}))});
}

/** Construct a fresh runtime from adapter-authored data and explicit evaluation
 * inputs. Formula values are recalculated, manual Pivot captures are retained,
 * and strict reconstruction validates the complete result before it escapes. */
export function importWorkbookRuntime(document: unknown, options: WorkbookLoadOptions,
  onListenerError: (error: unknown) => void): WorkbookLoadOutcome {
  if (typeof onListenerError !== "function") throw new TypeError("Expected an observer error reporter.");
  const imported = RuntimeImplementation.fromImport(document, options, onListenerError);
  return imported.status === "rejected" ? Object.freeze(imported) : Object.freeze({status: "loaded", runtime: facade(imported.runtime), report: imported.report});
}

function facade(runtime: RuntimeImplementation): WorkbookRuntime {
  return Object.freeze({
    snapshot: () => runtime.snapshot(),
    refreshRowHeights: () => runtime.refreshRowHeights(),
    composeHistory: (steps: Parameters<WorkbookRuntime["composeHistory"]>[0]) => runtime.composeHistory(steps),
    attachRowHeightResolver: (resolver: WorkbookRowHeightResolver) => runtime.attachRowHeightResolver(resolver),
    checkCellShift: (query: WorkbookCellShiftQuery) => runtime.checkCellShift(query),
    dispose: () => runtime.dispose(),
    pendingCommandCount: () => runtime.pendingCommandCount(),
    cancelPendingCommands: () => runtime.cancelPendingCommands(),
    setFormulaFunctionPacks: (packs: readonly FormulaFunctionPack[] | WorkbookFormulaFunctionPacks) => runtime.setFormulaFunctionPacks(packs),
    subscribePendingCommands: (listener: (count: number) => void) => {
      if (typeof listener !== "function") throw new TypeError("Expected a pending command listener.");
      return runtime.subscribePendingCommands(listener);
    },
    execute: (command: WorkbookCommand) => runtime.execute(command),
    submit: (command: WorkbookCommand) => runtime.submit(command),
    restore: (change: ReversibleChange, direction: "undo" | "redo") => runtime.restore(change, direction),
    restoreWithRowHeightRefresh: (change: ReversibleChange, direction: "undo" | "redo") => runtime.restoreWithRowHeightRefresh(change, direction),
    subscribe: (listener: (commit: WorkbookCommit) => void) => {
      if (typeof listener !== "function") throw new TypeError("Expected a workbook commit listener.");
      return runtime.subscribe(listener);
    },
  });
}
