import {historyExemptSheetFields} from "./model/document-sheet-fields";
import {runWorkbookOpenPlan} from "./internal/pivot-calculation-plan";
import type {WorkbookOpenCheckpoints} from "./preparation-scheduler";
import {prepareResolvedRowHeights} from "./prepare-resolved-row-heights";
import type {WorkbookRowHeightResolver} from "./row-height-resolver";
import {WorksheetCopyOriginStore} from "./internal/worksheet-copy-origins";
import {type NumericBackend} from "@msheet/core/numeric";
import type {WorkbookCommandEffects} from "./model/command-effects";
import type {WorkbookPreparationScheduler} from "./preparation-scheduler";
import {prepareAuthoredCommandBackground} from "./prepare-authored-command-background";
import {CellShiftAvailability, type WorkbookCellShiftQuery} from "./cell-shift-availability";
import {preparePivotRefreshBackground} from "./prepare-pivot-refresh-background";
import type { WorkbookStructuralChange } from "./model/structural-change";
import type { CommitOrigin } from "./internal/version-store";
import { resolveCalculationLimits, type CalculationLimits } from "./model/calculation-limits";
import { createWorkbookSnapshot, type WorkbookSnapshot } from "./create-workbook-snapshot";
import type { WorkbookCommand } from "./commands";
import { createEmptyWorkbook } from "./model/create-workbook";
import type { WorkbookState } from "./model/workbook";
import { CommandCoordinator, type CommandOutcome, type Preparation, type BackgroundPreparation } from "./internal/command-coordinator";
import type { Commit, ReversibleChange, Version, CommandIdentity } from "./internal/version-store";
import {ownCommandRejection, type CommandRejection} from "./command-rejection";
import { prepareWorkbookCommand } from "./prepare-command";
import type { PivotComputationExecutor } from "@msheet/pivot";
import { createFormulaEnvironment, sameFormulaEnvironment, readEnvironmentNumeric, bindFormulaEnvironmentNumeric } from "./formula-environment";
import type { FormulaFunctionPack } from "@msheet/formula/function-pack";
import { prepareWorkbookImport, planWorkbookImport } from "./prepare-workbook-import";
import { prepareWorkbookDocument, planWorkbookDocument, startWorkbookDocumentPreparation } from "./prepare-workbook-document";
import {ownData, type Immutable} from "./internal/owned-data";
import {exportWorkbookDocument} from "./export-workbook-document";
import {createWorkbookDocumentReader} from "./workbook-document-reader";
import {createUnmeteredBudget} from "./model/calculation-limits";
import type {WorkbookLoadReport} from "./load-report";
import type {WorkbookResultAgreement} from "./load-report";
import type { WorkbookCommandFeedback } from "./command-feedback";
import {prepareFormulaEnvironment} from "./prepare-formula-environment";
import {createWorkbookFormulaEnvironment, resolveCapturedFormulaFunctionPacks, type WorkbookFormulaFunctionPacks} from "./captured-formula-function-packs";

type FormulaEnvironment = ReturnType<typeof createFormulaEnvironment>;
type RuntimeCommand = WorkbookCommand | {readonly kind: "runtime.setFormulaEnvironment"; readonly environment: object}
  | {readonly kind: "runtime.refreshRowHeights"; readonly request: object}
  | {readonly kind: "runtime.restoreHistory"; readonly request: object};
type RuntimePreparation = Preparation<WorkbookState, WorkbookCommandFeedback, WorkbookCommandEffects>
  | BackgroundPreparation<WorkbookState, WorkbookCommandFeedback, WorkbookCommandEffects>;

export type WorkbookRuntimeOptions = NonNullable<Parameters<typeof createEmptyWorkbook>[0]> & {
  readonly calculationLimits?: Partial<CalculationLimits>;
  /** Trusted arithmetic service, captured per runtime and never persisted. */
  readonly numericBackend?: NumericBackend;
  readonly formulaFunctionPacks?: readonly FormulaFunctionPack[];
  /** Captured host metadata takes precedence over raw formulaFunctionPacks. */
  readonly capturedFormulaFunctionPacks?: WorkbookFormulaFunctionPacks;
  /** Trusted host execution policy. It receives captured data, never workbook
   * state or publication authority. Omission runs Pivot calculations inline. */
  readonly pivotComputationExecutor?: PivotComputationExecutor;
  readonly preparationScheduler?: WorkbookPreparationScheduler;
};
export type WorkbookLoadOptions = Pick<WorkbookRuntimeOptions, "numericBackend" | "calculationLimits" | "formulaFunctionPacks" | "capturedFormulaFunctionPacks" | "pivotComputationExecutor" | "preparationScheduler"> & {
  /** "strict" (default) refuses a document whose saved results differ from recalculation; "recompute" opens the recalculated
   * workbook and reports the differences. A host choice, never read from the document. */
  readonly resultAgreement?: WorkbookResultAgreement;
};
interface PreparedRuntime {
  readonly state: Immutable<WorkbookState>;
  readonly limits: CalculationLimits;
  readonly registry: ReturnType<typeof createFormulaEnvironment>;
}
declare const preparedLoadBrand: unique symbol;
/** A complete load, captured under one host environment. Only a new runtime
 * may consume it; it grants no authority over an existing workbook. */
export interface PreparedWorkbookLoad {readonly [preparedLoadBrand]: true}
const preparedLoads = new WeakMap<PreparedWorkbookLoad, PreparedRuntime & {readonly report: WorkbookLoadReport}>();
export type WorkbookLoadPreparationOutcome = {
  readonly status: "prepared";
  readonly prepared: PreparedWorkbookLoad;
  readonly settings: Immutable<WorkbookState["document"]["settings"]>;
  readonly report: WorkbookLoadReport;
} | CommandRejection;
export type WorkbookLoadMechanics = Pick<WorkbookLoadOptions, "pivotComputationExecutor" | "preparationScheduler">;

function requirePreparedLoad(prepared: PreparedWorkbookLoad) {
  const load = prepared && preparedLoads.get(prepared);
  if (!load) throw new TypeError("Expected an unused prepared workbook load.");
  return load;
}
export interface WorkbookCommandSubmission {
  readonly identity: CommandIdentity;
  readonly result: Promise<WorkbookCommandOutcome>;
  /** Cancel this queued or pending command only. False after settlement. */
  cancel(): boolean;
}
export interface WorkbookCommit {
  readonly historyTransparent?: true;
  readonly historyRefresh?: ReversibleChange;
  readonly origin: CommitOrigin;
  readonly structure: readonly WorkbookStructuralChange[];
  readonly duplicateRemovals?: WorkbookCommandFeedback["duplicateRemovals"];
  readonly before: WorkbookSnapshot;
  readonly after: WorkbookSnapshot;
  readonly history: ReversibleChange;
}
export type WorkbookCommandOutcome = WorkbookCommandFeedback & (
  | {readonly status: "committed"; readonly commit: WorkbookCommit}
  | {readonly status: "unchanged"; readonly snapshot: WorkbookSnapshot}
  | CommandRejection);

/** Development runtime. Not yet exported from the package: feature and adapter
 * parity are required before consumers migrate. There is no legacy kernel. */
export class WorkbookRuntime {
  #disposed = false;
  readonly #restorationRequests = new WeakMap<object, {change: ReversibleChange; direction: "undo" | "redo"}>();
  readonly #rowHeightRefreshRequests = new WeakSet<object>();
  readonly #refreshRevisionBases = new WeakMap<Version<WorkbookState>, number>();
  #rowHeightResolver: WorkbookRowHeightResolver | undefined;
  readonly #numeric: NumericBackend;
  readonly #copyOrigins: WorksheetCopyOriginStore;
  readonly #cellShiftAvailability: CellShiftAvailability;
  readonly #coordinator: CommandCoordinator<WorkbookState, RuntimeCommand, WorkbookCommandFeedback, WorkbookCommandEffects>;
  readonly #limits: CalculationLimits;
  // Environment ownership follows immutable state identity through history.
  // Host functions stay outside document data; snapshots capture their own view.
  readonly #environments = new WeakMap<Immutable<WorkbookState>, FormulaEnvironment>();
  readonly #environmentCommands = new WeakMap<object, FormulaEnvironment>();
  readonly #snapshots = new WeakMap<Version<WorkbookState>, WorkbookSnapshot>();
  readonly #commits = new WeakMap<Commit<WorkbookState, WorkbookCommandEffects>, WorkbookCommit>();
  readonly #listeners = new WeakMap<(commit: WorkbookCommit) => void, (commit: Commit<WorkbookState, WorkbookCommandEffects>) => void>();

  constructor(options: WorkbookRuntimeOptions, onListenerError: (error: unknown) => void, prepared?: PreparedRuntime) {
    const { numericBackend, formulaFunctionPacks, capturedFormulaFunctionPacks, calculationLimits, pivotComputationExecutor, preparationScheduler, ...documentOptions } = options;
    if (preparationScheduler !== undefined && typeof preparationScheduler !== "function") throw new TypeError("Expected a workbook preparation scheduler.");
    const limits = prepared?.limits ?? resolveCalculationLimits(calculationLimits);
    this.#limits = limits;
    const registry = prepared?.registry ?? createWorkbookFormulaEnvironment({formulaFunctionPacks, capturedFormulaFunctionPacks, numericBackend});
    this.#numeric = readEnvironmentNumeric(registry);
    const initial = ownData(prepared?.state ?? createEmptyWorkbook(documentOptions));
    this.#environments.set(initial, registry);
    this.#copyOrigins = new WorksheetCopyOriginStore(initial);
    const prepare = (base: Version<WorkbookState>, command: Immutable<RuntimeCommand>): RuntimePreparation => {
      const current = this.#environment(base.state);
      if (command?.kind === "runtime.restoreHistory") {
        const request = command.request && this.#restorationRequests.get(command.request);
        if (!request) return {status: "rejected", code: "invalidRestoration", message: "History restoration requires a trusted host request."};
        const target = this.#coordinator.prepareRestoration(base, request.change, request.direction);
        if (!target.ok) return {status: "rejected", code: target.reason, message: "History does not apply to the current workbook version."};
        const state = carryHistoryExemptSheetFields(base.state, target.target);
        const result = this.#retainEnvironment({status: "prepared" as const, state, restoration: target.handle}, this.#environment(target.target), target.target);
        const resolver = this.#rowHeightResolver;
        return !resolver ? result : this.#resolveRowHeights(result, base, null, resolver,
          latest => prepare(latest, command), target.target);
      }
      if (command?.kind === "runtime.refreshRowHeights") {
        if (!command.request || !this.#rowHeightRefreshRequests.has(command.request))
          return {status: "rejected", code: "invalidRowHeightRefresh", message: "Row measurement refresh requires a trusted host request."};
        const resolver = this.#rowHeightResolver;
        return !resolver ? {status: "unchanged"} : this.#resolveRowHeights(
          {status: "prepared", state: base.state, effects: {structure: [], historyTransparent: true}},
          base, null, resolver, latest => prepare(latest, command));
      }

      if (command?.kind === "runtime.setFormulaEnvironment") {
        const next = command.environment && this.#environmentCommands.get(command.environment);
        if (!next) return {status: "rejected", code: "invalidFormulaEnvironment", message: "Formula environments require trusted host configuration."};
        if (sameFormulaEnvironment(current, next)) return {status: "unchanged"};
        const result = this.#retainEnvironment(prepareFormulaEnvironment(base.state, next, limits, pivotComputationExecutor, preparationScheduler), next, base.state);
        const resolver = this.#rowHeightResolver;
        return !resolver ? result : this.#resolveRowHeights(result, base, null, resolver, latest => prepare(latest, command));
      }
      const refreshBase = this.#refreshRevisionBases.get(base);
      if (refreshBase !== undefined) command = rebaseRefreshRevision(command, refreshBase, base.revision);
      const result = !pivotComputationExecutor && !preparationScheduler ? prepareWorkbookCommand(base, command, current, limits, undefined, undefined, this.#copyOrigins.read(base.state))
        : command?.kind === "pivot.refresh" ? preparePivotRefreshBackground(base, command, current, limits, pivotComputationExecutor, preparationScheduler)
        : prepareAuthoredCommandBackground(base, command, current, limits, pivotComputationExecutor, preparationScheduler, this.#copyOrigins.read(base.state));
      const retained = this.#retainEnvironment(command?.kind === "sheet.setZoom" ? markHistoryTransparent(result) : result, current, base.state);
      const resolver = this.#rowHeightResolver;
      return !resolver || command?.kind === "sheet.setZoom" ? retained : this.#resolveRowHeights(retained, base, command, resolver, next => prepare(next, command));
    };
    this.#coordinator = new CommandCoordinator(initial, prepare, onListenerError);
    this.#cellShiftAvailability = new CellShiftAvailability(() => this.#coordinator.read(), (base, command) =>
      prepareAuthoredCommandBackground(base, command, this.#environment(base.state), limits, pivotComputationExecutor, preparationScheduler));
    this.#coordinator.subscribe(commit => {
      if (commit.effects?.historyTransparent)
        this.#refreshRevisionBases.set(commit.after, this.#refreshRevisionBases.get(commit.before) ?? commit.before.revision);
      this.#cellShiftAvailability.invalidate();
    });
  }

  static fromDocument(input: unknown, options: WorkbookLoadOptions, onListenerError: (error: unknown) => void) {
    const prepared = WorkbookRuntime.prepareLoad(input, options);
    return prepared.status === "rejected" ? prepared : WorkbookRuntime.fromPreparedLoad(prepared.prepared, options, onListenerError);
  }

  static prepareLoad(input: unknown, options: WorkbookLoadOptions): WorkbookLoadPreparationOutcome {
    const limits = resolveCalculationLimits(options.calculationLimits);
    const registry = createWorkbookFormulaEnvironment(options);
    const prepared = prepareWorkbookDocument(input, registry, limits, readResultAgreement(options), true);
    return WorkbookRuntime.sealPreparedLoad(prepared, registry, limits);
  }

  private static sealPreparedLoad(prepared: ReturnType<typeof prepareWorkbookDocument>, registry: ReturnType<typeof createWorkbookFormulaEnvironment>, limits: CalculationLimits): WorkbookLoadPreparationOutcome {
    if (prepared.status === "rejected") return prepared;
    if (prepared.status !== "prepared") throw new Error("Document loading did not produce a complete state.");
    const handle = Object.freeze({}) as PreparedWorkbookLoad;
    preparedLoads.set(handle, {state: prepared.state, registry, limits, report: prepared.report});
    return Object.freeze({status: "prepared", prepared: handle, settings: prepared.state.document.settings, report: prepared.report});
  }

  static preparedLoadDocument(prepared: PreparedWorkbookLoad) {
    return exportWorkbookDocument(requirePreparedLoad(prepared).state, createUnmeteredBudget());
  }

  static preparedLoadReader(prepared: PreparedWorkbookLoad) {
    return createWorkbookDocumentReader(requirePreparedLoad(prepared).state);
  }

  static fromPreparedLoad(prepared: PreparedWorkbookLoad, mechanics: WorkbookLoadMechanics, onListenerError: (error: unknown) => void) {
    const load = requirePreparedLoad(prepared);
    // Transfer before constructor work: a failed construction cannot leave a
    // capability available for a second owner. Only mechanics may be supplied.
    preparedLoads.delete(prepared);
    return {status: "loaded" as const, report: load.report, runtime: new WorkbookRuntime({pivotComputationExecutor: mechanics.pivotComputationExecutor,
      preparationScheduler: mechanics.preparationScheduler}, onListenerError, load)};
  }

  /** Cooperative load: the host scheduler runs between bounded steps. Cancelling
   * (or any failure) creates no runtime and publishes nothing. */
  static startFromDocument(input: unknown, options: WorkbookLoadOptions, onListenerError: (error: unknown) => void) {
    const limits = resolveCalculationLimits(options.calculationLimits);
    const registry = createWorkbookFormulaEnvironment(options);
    const preparation = startWorkbookDocumentPreparation(input, registry, limits, options.preparationScheduler, readResultAgreement(options), true);
    let cancelled = false;
    const result = preparation.result.then(prepared => {
      if (cancelled) return {status: "rejected" as const, code: "loadCancelled", message: "Workbook loading was cancelled."};
      if (prepared.status === "rejected") return prepared;
      if (prepared.status !== "prepared") throw new Error("Document loading did not produce a complete state.");
      return {status: "loaded" as const, report: prepared.report, runtime: new WorkbookRuntime({pivotComputationExecutor: options.pivotComputationExecutor, preparationScheduler: options.preparationScheduler}, onListenerError, {state: prepared.state, registry, limits})};
    }, error => {
      if (cancelled) return {status: "rejected" as const, code: "loadCancelled", message: "Workbook loading was cancelled."};
      throw error;
    });
    return Object.freeze({result, cancel() {cancelled = true; preparation.cancel();}});
  }

  static prepareImportLoad(input: unknown, options: WorkbookLoadOptions): WorkbookLoadPreparationOutcome {
    const limits = resolveCalculationLimits(options.calculationLimits);
    const registry = createWorkbookFormulaEnvironment(options);
    const prepared = prepareWorkbookImport(input, registry, limits);
    return WorkbookRuntime.sealPreparedLoad(prepared, registry, limits);
  }

  static async prepareOpenLoad(input: unknown, options: WorkbookLoadOptions, checkpoints: WorkbookOpenCheckpoints, imported: boolean): Promise<WorkbookLoadPreparationOutcome> {
    const limits = resolveCalculationLimits(options.calculationLimits);
    const registry = createWorkbookFormulaEnvironment(options);
    const prepared = await runWorkbookOpenPlan(progress => imported ? planWorkbookImport(input, registry, limits, progress)
      : planWorkbookDocument(input, registry, limits, readResultAgreement(options), true, progress), checkpoints);
    return WorkbookRuntime.sealPreparedLoad(prepared, registry, limits);
  }

  static fromImport(input: unknown, options: WorkbookLoadOptions, onListenerError: (error: unknown) => void) {
    const prepared = WorkbookRuntime.prepareImportLoad(input, options);
    return prepared.status === "rejected" ? prepared : WorkbookRuntime.fromPreparedLoad(prepared.prepared, options, onListenerError);
  }

  /** Internal development inspection; excluded from the eventual public facade. */
  read() { return this.#coordinator.read(); }
  snapshot() { return this.#snapshot(this.#coordinator.read()); }
  pendingCommandCount(): number { return this.#coordinator.pendingCommandCount(); }
  subscribePendingCommands(listener: (count: number) => void): () => void { return this.#coordinator.subscribePendingCommands(listener); }
  cancelPendingCommands(): boolean { return this.#coordinator.cancelPendingCommands(); }
  checkCellShift(query: WorkbookCellShiftQuery) { return this.#cellShiftAvailability.check(query); }
  dispose(): void { this.#disposed = true; this.#rowHeightResolver = undefined; this.#cellShiftAvailability.dispose(); this.#coordinator.dispose(); }
  /** A host lease changes future preparations only; stale cleanup cannot detach
   * a newer grid's resolver. The service never receives publication authority. */
  attachRowHeightResolver(resolver: WorkbookRowHeightResolver): () => void {
    if (this.#disposed) throw new Error("Workbook runtime is disposed.");
    if (typeof resolver !== "function") throw new TypeError("Expected a row height resolver.");
    const installed: WorkbookRowHeightResolver = input => resolver(input);
    this.#rowHeightResolver = installed;
    return () => {if (this.#rowHeightResolver === installed) this.#rowHeightResolver = undefined;};
  }
  /** Re-measure the current workbook without an authored command. The ticket
   * cancels this refresh only; stale work is prepared against the latest base. */
  refreshRowHeights(): WorkbookCommandSubmission {
    const request = ownData({}); this.#rowHeightRefreshRequests.add(request);
    const submission = this.#coordinator.submit({kind: "runtime.refreshRowHeights", request});
    return Object.freeze({identity: submission.identity, result: submission.result.then(result => this.#outcome(result)), cancel: submission.cancel});
  }
  composeHistory(steps: readonly {readonly change: ReversibleChange; readonly direction: "undo" | "redo"}[]): ReversibleChange | null {
    return this.#coordinator.composeHistory(steps);
  }
  /** Trusted host operation. Function implementations are captured outside the
   * data-command surface; installation is queued and produces exact history. */
  setFormulaFunctionPacks(packs: readonly FormulaFunctionPack[] | WorkbookFormulaFunctionPacks): Promise<WorkbookCommandOutcome> {
    const registry = bindFormulaEnvironmentNumeric(Array.isArray(packs) ? createFormulaEnvironment(packs)
      : resolveCapturedFormulaFunctionPacks(packs as WorkbookFormulaFunctionPacks), this.#numeric);
    const environment = ownData({});
    this.#environmentCommands.set(environment, registry);
    return this.#coordinator.execute({kind: "runtime.setFormulaEnvironment", environment}).then(result => this.#outcome(result));
  }
  submit(command: WorkbookCommand): WorkbookCommandSubmission {
    const submission = this.#coordinator.submit(command);
    return Object.freeze({identity: submission.identity, result: submission.result.then(result => this.#outcome(result)), cancel: submission.cancel});
  }
  execute(command: WorkbookCommand): Promise<WorkbookCommandOutcome> {
    return this.#coordinator.execute(command).then(result => this.#outcome(result));
  }
  restore(change: ReversibleChange, direction: "undo" | "redo"): Promise<WorkbookCommandOutcome> {
    if (direction !== "undo" && direction !== "redo") {
      return Promise.resolve(Object.freeze({status: "rejected", code: "invalidHistoryDirection", message: "Expected undo or redo."}));
    }
    return this.#coordinator.restore(change, direction).then(result => this.#outcome(result));
  }
  /** Session restoration carries history-exempt presentation fields and refreshes
   * derived geometry before one publication.
   * Plain restore remains exact for callers holding original capabilities. */
  restoreWithHistoryRefresh(change: ReversibleChange, direction: "undo" | "redo"): Promise<WorkbookCommandOutcome> {
    if (direction !== "undo" && direction !== "redo") return this.restore(change, direction);
    const request = ownData({}); this.#restorationRequests.set(request, {change, direction});
    return this.#coordinator.execute({kind: "runtime.restoreHistory", request}).then(result => this.#outcome(result));
  }
  subscribe(listener: (commit: WorkbookCommit) => void) {
    let wrapped = this.#listeners.get(listener);
    if (!wrapped) {
      wrapped = commit => listener(this.#commit(commit));
      this.#listeners.set(listener, wrapped);
    }
    return this.#coordinator.subscribe(wrapped);
  }

  #snapshot(version: Version<WorkbookState>, committed = true, previousContent?: WorkbookSnapshot): WorkbookSnapshot {
    let snapshot = this.#snapshots.get(version);
    if (!snapshot) {
      snapshot = createWorkbookSnapshot(version, this.#limits, this.#environment(version.state), this.#copyOrigins.read(version.state), committed, false, previousContent);
      this.#snapshots.set(version, snapshot);
    }
    return snapshot;
  }
  #environment(state: Immutable<WorkbookState>): FormulaEnvironment {
    const registry = this.#environments.get(state);
    if (!registry) throw new Error("Workbook version has no formula environment.");
    return registry;
  }
  #retainEnvironment(result: Preparation<WorkbookState, WorkbookCommandFeedback, WorkbookCommandEffects>, registry: FormulaEnvironment, baseState: Immutable<WorkbookState>): Preparation<WorkbookState, WorkbookCommandFeedback, WorkbookCommandEffects>;
  #retainEnvironment(result: RuntimePreparation, registry: FormulaEnvironment, baseState: Immutable<WorkbookState>): RuntimePreparation;
  #retainEnvironment(result: RuntimePreparation, registry: FormulaEnvironment, baseState: Immutable<WorkbookState>): RuntimePreparation {
    if (result.status === "prepared") {
      const state = ownData(result.state);
      const previous = this.#environments.get(state);
      if (previous && previous !== registry) throw new Error("Cannot replace the formula environment of a retained workbook state.");
      this.#environments.set(state, registry);
      this.#copyOrigins.retain(baseState, state);
      return {...result, state};
    }
    if (result.status !== "pending") return result;
    return {...result, result: result.result.then(next => this.#retainEnvironment(next, registry, baseState)),
      ...(result.reprepare ? {reprepare: (base: Version<WorkbookState>): RuntimePreparation => {
        if (this.#environment(base.state) !== registry)
          return {status: "rejected", code: "stale", message: "Formula functions changed while this command was calculating."};
        return this.#retainEnvironment(result.reprepare!(base), registry, base.state);
      }} : {}),
    };
  }
  #resolveRowHeights(result: RuntimePreparation, base: Version<WorkbookState>, command: Immutable<WorkbookCommand> | null,
    resolver: WorkbookRowHeightResolver, reprepare: (base: Version<WorkbookState>) => RuntimePreparation, provenanceState: Immutable<WorkbookState> = base.state): RuntimePreparation {
    if (result.status !== "prepared" && result.status !== "pending") return result;
    const cancellation = createRowMeasurementCancellation();
    const canceledOutcome = {status: "rejected" as const, code: "canceled", message: "Row measurement canceled."};
    const resolve = async (prepared: Preparation<WorkbookState, WorkbookCommandFeedback, WorkbookCommandEffects> | null) => {
      if (cancellation.isCanceled() || prepared === null) return canceledOutcome;
      if (prepared.status !== "prepared") return prepared;
      const state = ownData(prepared.state);
      const candidate = this.#snapshot(Object.freeze({state, revision: base.revision}), false);
      const measured = await Promise.race([resolver({before: this.#snapshot(base), candidate, command,
        structure: prepared.effects?.structure ?? [], automaticRows: (prepared.restoration ? provenanceState : state).automaticRows ?? [], isCanceled: cancellation.isCanceled}), cancellation.promise]);
      if (cancellation.isCanceled()) return canceledOutcome;
      if (measured === null) throw new TypeError("Expected a row measurement result.");
      const resolved = prepareResolvedRowHeights(state, measured, this.#limits);
      if (prepared.effects?.historyTransparent && resolved.state === base.state) return {status: "unchanged" as const};
      return this.#retainEnvironment({...prepared, state: resolved.state}, this.#environment(state), provenanceState);
    };
    return {status: "pending", ...(result.status === "prepared" && result.effects?.historyTransparent ? {maintenance: true as const} : {}), result: Promise.race([result.status === "pending" ? result.result : Promise.resolve(result), cancellation.promise]).then(resolve),
      cancel: () => {cancellation.cancel(); if (result.status === "pending") result.cancel();},
      reprepare, restartOnPublication: result.status === "pending" ? result.restartOnPublication : () => true};
  }
  #commit(commit: Commit<WorkbookState, WorkbookCommandEffects>): WorkbookCommit {
    let result = this.#commits.get(commit);
    if (!result) {
      const before = this.#snapshot(commit.before);
      const content = commit.effects?.historyTransparent && sameWorkbookContent(commit.before.state, commit.after.state)
        && this.#environment(commit.before.state) === this.#environment(commit.after.state) ? before : undefined;
      result = Object.freeze({before, after: this.#snapshot(commit.after, true, content), history: commit.history, origin: commit.origin, ...(commit.historyRefresh ? {historyRefresh: commit.historyRefresh} : {}), ...(commit.effects?.historyTransparent ? {historyTransparent: true as const} : {}), structure: commit.effects?.structure ?? Object.freeze([]), ...(commit.effects?.duplicateRemovals ? {duplicateRemovals: commit.effects.duplicateRemovals} : {})});
      this.#commits.set(commit, result);
    }
    return result;
  }
  #outcome(outcome: CommandOutcome<WorkbookState, WorkbookCommandFeedback, WorkbookCommandEffects>): WorkbookCommandOutcome {
    const feedback = outcome.feedback ?? {};
    if (outcome.status === "rejected") return Object.freeze({...ownCommandRejection(outcome), ...feedback});
    return outcome.status === "committed"
      ? Object.freeze({status: "committed", commit: this.#commit(outcome.commit), ...feedback})
      : Object.freeze({status: "unchanged", snapshot: this.#snapshot(outcome.version), ...feedback});
  }
}

function readResultAgreement(options: WorkbookLoadOptions): WorkbookResultAgreement {
  const agreement = options.resultAgreement ?? "strict";
  if (agreement !== "strict" && agreement !== "recompute") throw new TypeError("Expected strict or recompute result agreement.");
  return agreement;
}

// Keep a retained host cancellation probe outside any workbook lexical scope.
function createRowMeasurementCancellation() {
  let canceled = false, finish!: (value: null) => void;
  const promise = new Promise<null>(resolve => {finish = resolve;});
  return {promise, isCanceled: () => canceled, cancel: () => {canceled = true; finish(null);}};
}

// History-transparent commands change presentation only. Cell edits captured at any
// version of the same uninterrupted refresh sequence remain valid. Restores
// and authored commands end that sequence, retaining ordinary stale guards.
function rebaseRefreshRevision(command: Immutable<WorkbookCommand>, first: number, revision: number): Immutable<WorkbookCommand> {
  if (command.kind === "workbook.batch") return ownData({...command, commands: command.commands.map(next => rebaseCellRefreshRevision(next, first, revision))});
  return rebaseCellRefreshRevision(command, first, revision);
}
function rebaseCellRefreshRevision(command: Immutable<Exclude<WorkbookCommand, {kind: "workbook.batch"}>>, first: number, revision: number): Immutable<Exclude<WorkbookCommand, {kind: "workbook.batch"}>> {
  if ((command.kind === "cells.write" || command.kind === "cells.edit" || command.kind === "cells.editMany")
    && Number.isSafeInteger(command.expectedRevision) && command.expectedRevision! >= first && command.expectedRevision! < revision)
    return ownData({...command, expectedRevision: revision});
  return command;
}

function markHistoryTransparent(result: Preparation<WorkbookState, WorkbookCommandFeedback, WorkbookCommandEffects>): Preparation<WorkbookState, WorkbookCommandFeedback, WorkbookCommandEffects>;
function markHistoryTransparent(result: RuntimePreparation): RuntimePreparation;
function markHistoryTransparent(result: RuntimePreparation): RuntimePreparation {
  if (result.status === "prepared") return {...result, effects: {...result.effects, structure: result.effects?.structure ?? [], historyTransparent: true}};
  if (result.status === "pending") throw new Error("sheet.setZoom must prepare synchronously.");
  return result;
}

function carryHistoryExemptSheetFields(base: Immutable<WorkbookState>, target: Immutable<WorkbookState>): Immutable<WorkbookState> {
  let sheets = target.document.sheets;
  for (const id of target.document.sheetOrder) {
    if (!Object.hasOwn(base.document.sheets, id)) continue;
    for (const field of historyExemptSheetFields) {
      const value = base.document.sheets[id][field];
      if (sheets[id][field] === value) continue;
      const sheet = {...sheets[id]};
      if (value === undefined) delete sheet[field];
      else sheet[field] = value;
      sheets = {...sheets, [id]: ownData(sheet)};
    }
  }
  return sheets === target.document.sheets ? target : ownData({...target, document: {...target.document, sheets}});
}

/** Reference comparisons are sufficient: sealed commands structurally share
 * unchanged data. Never carry semantic caches over an unrecognized change. */
function sameWorkbookContent(before: Immutable<WorkbookState>, after: Immutable<WorkbookState>): boolean {
  for (const key of new Set([...Object.keys(before), ...Object.keys(after)]) as Set<keyof WorkbookState>)
    if (key !== "document" && before[key] !== after[key]) return false;
  for (const key of new Set([...Object.keys(before.document), ...Object.keys(after.document)]) as Set<keyof WorkbookState["document"]>)
    if (key !== "sheets" && before.document[key] !== after.document[key]) return false;
  const beforeSheets = before.document.sheets, afterSheets = after.document.sheets;
  if (Object.keys(beforeSheets).length !== Object.keys(afterSheets).length) return false;
  for (const id of Object.keys(beforeSheets)) {
    if (!Object.hasOwn(afterSheets, id)) return false;
    const a = beforeSheets[id], b = afterSheets[id];
    for (const key of new Set([...Object.keys(a), ...Object.keys(b)]) as Set<keyof typeof a>)
      if (!historyExemptSheetFields.some(field => field === key) && a[key] !== b[key]) return false;
  }
  return true;
}
