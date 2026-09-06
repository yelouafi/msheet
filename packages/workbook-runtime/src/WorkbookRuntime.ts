import type { WorkbookStructuralChange } from "./model/structural-change";
import type { CommitOrigin } from "./internal/version-store";
import { resolveCalculationLimits, type CalculationLimits } from "./model/calculation-limits";
import { createWorkbookSnapshot, type WorkbookSnapshot } from "./create-workbook-snapshot";
import type { WorkbookCommand } from "./commands";
import { createEmptyWorkbook } from "./model/create-workbook";
import type { WorkbookState } from "./model/workbook";
import { CommandCoordinator, type CommandOutcome } from "./internal/command-coordinator";
import type { Commit, ReversibleChange, Version } from "./internal/version-store";
import type { CommandRejection } from "./command-rejection";
import { prepareWorkbookCommand } from "./prepare-command";
import { createFormulaEnvironment } from "./formula-environment";
import type { FormulaFunctionPack } from "@msheet/formula/function-pack";
import { prepareWorkbookDocument } from "./prepare-workbook-document";
import type { Immutable } from "./internal/owned-data";
import type { ValidationFeedback } from "./validation-issue";

export type WorkbookRuntimeOptions = NonNullable<Parameters<typeof createEmptyWorkbook>[0]> & {
  readonly calculationLimits?: Partial<CalculationLimits>;
  readonly formulaFunctionPacks?: readonly FormulaFunctionPack[];
};
export type WorkbookLoadOptions = Pick<WorkbookRuntimeOptions, "calculationLimits" | "formulaFunctionPacks">;
interface PreparedRuntime {
  readonly state: Immutable<WorkbookState>;
  readonly limits: CalculationLimits;
  readonly registry: ReturnType<typeof createFormulaEnvironment>;
}
export interface WorkbookCommit {
  readonly origin: CommitOrigin;
  readonly structure: readonly WorkbookStructuralChange[];
  readonly before: WorkbookSnapshot;
  readonly after: WorkbookSnapshot;
  readonly history: ReversibleChange;
}
export type WorkbookCommandOutcome = ValidationFeedback & (
  | {readonly status: "committed"; readonly commit: WorkbookCommit}
  | {readonly status: "unchanged"; readonly snapshot: WorkbookSnapshot}
  | CommandRejection);

/** Development runtime. Not yet exported from the package: feature and adapter
 * parity are required before consumers migrate. There is no legacy kernel. */
export class WorkbookRuntime {
  readonly #coordinator: CommandCoordinator<WorkbookState, WorkbookCommand, ValidationFeedback, readonly WorkbookStructuralChange[]>;
  readonly #limits: CalculationLimits;
  readonly #registry: ReturnType<typeof createFormulaEnvironment>;
  readonly #snapshots = new WeakMap<Version<WorkbookState>, WorkbookSnapshot>();
  readonly #commits = new WeakMap<Commit<WorkbookState, readonly WorkbookStructuralChange[]>, WorkbookCommit>();
  readonly #listeners = new WeakMap<(commit: WorkbookCommit) => void, (commit: Commit<WorkbookState, readonly WorkbookStructuralChange[]>) => void>();

  constructor(options: WorkbookRuntimeOptions, onListenerError: (error: unknown) => void, prepared?: PreparedRuntime) {
    const { formulaFunctionPacks, calculationLimits, ...documentOptions } = options;
    const limits = prepared?.limits ?? resolveCalculationLimits(calculationLimits);
    this.#limits = limits;
    const registry = prepared?.registry ?? createFormulaEnvironment(formulaFunctionPacks ?? []);
    this.#registry = registry;
    this.#coordinator = new CommandCoordinator(prepared?.state ?? createEmptyWorkbook(documentOptions), (base, command) => prepareWorkbookCommand(base, command, registry, limits), onListenerError);
  }

  static fromDocument(input: unknown, options: WorkbookLoadOptions, onListenerError: (error: unknown) => void) {
    const limits = resolveCalculationLimits(options.calculationLimits);
    const registry = createFormulaEnvironment(options.formulaFunctionPacks ?? []);
    const prepared = prepareWorkbookDocument(input, registry, limits);
    if (prepared.status === "rejected") return prepared;
    if (prepared.status !== "prepared") throw new Error("Document loading did not produce a complete state.");
    return {status: "loaded" as const, runtime: new WorkbookRuntime({}, onListenerError, {state: prepared.state, registry, limits})};
  }

  /** Internal development inspection; excluded from the eventual public facade. */
  read() { return this.#coordinator.read(); }
  snapshot() { return this.#snapshot(this.#coordinator.read()); }
  execute(command: WorkbookCommand): Promise<WorkbookCommandOutcome> {
    return this.#coordinator.execute(command).then(result => this.#outcome(result));
  }
  restore(change: ReversibleChange, direction: "undo" | "redo"): Promise<WorkbookCommandOutcome> {
    if (direction !== "undo" && direction !== "redo") {
      return Promise.resolve(Object.freeze({status: "rejected", code: "invalidHistoryDirection", message: "Expected undo or redo."}));
    }
    return this.#coordinator.restore(change, direction).then(result => this.#outcome(result));
  }
  subscribe(listener: (commit: WorkbookCommit) => void) {
    let wrapped = this.#listeners.get(listener);
    if (!wrapped) {
      wrapped = commit => listener(this.#commit(commit));
      this.#listeners.set(listener, wrapped);
    }
    return this.#coordinator.subscribe(wrapped);
  }

  #snapshot(version: Version<WorkbookState>): WorkbookSnapshot {
    let snapshot = this.#snapshots.get(version);
    if (!snapshot) {
      snapshot = createWorkbookSnapshot(version, this.#limits, this.#registry);
      this.#snapshots.set(version, snapshot);
    }
    return snapshot;
  }
  #commit(commit: Commit<WorkbookState, readonly WorkbookStructuralChange[]>): WorkbookCommit {
    let result = this.#commits.get(commit);
    if (!result) {
      result = Object.freeze({before: this.#snapshot(commit.before), after: this.#snapshot(commit.after), history: commit.history, origin: commit.origin, structure: commit.effects ?? Object.freeze([])});
      this.#commits.set(commit, result);
    }
    return result;
  }
  #outcome(outcome: CommandOutcome<WorkbookState, ValidationFeedback, readonly WorkbookStructuralChange[]>): WorkbookCommandOutcome {
    const feedback = outcome.feedback?.validation?.length ? {validation: outcome.feedback.validation} : {};
    if (outcome.status === "rejected") return Object.freeze({status: outcome.status, code: outcome.code, message: outcome.message, ...feedback});
    return outcome.status === "committed"
      ? Object.freeze({status: "committed", commit: this.#commit(outcome.commit), ...feedback})
      : Object.freeze({status: "unchanged", snapshot: this.#snapshot(outcome.version), ...feedback});
  }
}
