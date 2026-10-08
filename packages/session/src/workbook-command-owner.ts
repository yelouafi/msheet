import { ownData } from "@msheet/core/owned-data";
import {
  WorkbookHistoryTimeline,
  type HistoryTimelineWorkbook,
  type WorkbookHistoryReadModel,
} from "./workbook-history-timeline";

export interface SessionWorkbookCommandPort<Command, Change, Outcome> extends HistoryTimelineWorkbook<Change, Outcome> {
  execute(command: Command): Promise<Outcome>;
}

/** One session submission order for edits, undo, redo and history clearing.
 * Host code must route mutations through this owner once it is installed.
 * The workbook still validates every operation against its committed version. */
export class WorkbookCommandOwner<Command, Change, Outcome> {
  readonly #workbook: SessionWorkbookCommandPort<Command, Change, Outcome>;
  readonly #history: WorkbookHistoryTimeline<Change, Outcome>;
  #tail: Promise<void> = Promise.resolve();
  #submissionTail: Promise<void> = Promise.resolve();
  #disposed = false;

  constructor(workbook: SessionWorkbookCommandPort<Command, Change, Outcome>, onListenerError: (error: unknown) => void, historyLimit = 50) {
    this.#workbook = workbook;
    this.#history = new WorkbookHistoryTimeline(workbook, onListenerError, historyLimit);
  }
  execute(command: Command): Promise<Outcome> { return this.#dispatch(command, "foreground"); }
  /** Release submission order after starting owner-validated background work.
   * Publication order still determines history; foreground operations stay serialized. */
  executeBackground(command: Command): Promise<Outcome> { return this.#dispatch(command, "background"); }
  /** Report-scoped commands may overlap an already-started foreground calculation.
   * The workbook must validate their captured owners and reprepare conflicts. */
  executeConcurrent(command: Command): Promise<Outcome> { return this.#dispatch(command, "concurrent"); }
  #dispatch(command: Command, mode: "foreground" | "background" | "concurrent"): Promise<Outcome> {
    if (this.#disposed) return Promise.reject(new Error("Workbook command owner is disposed."));
    let captured: Command;
    // The cast restores the input-only port type; the owned graph is never
    // mutated here and the workbook accepts frozen command records.
    try { captured = ownData(command) as Command; }
    catch (error) { return Promise.reject(error); }
    if (mode === "background") return this.#enqueue(() => ({result: this.#workbook.execute(captured)})).then(ticket => ticket.result);
    if (mode === "concurrent") {
      const started = this.#submissionTail.then(() => {
        if (this.#disposed) throw new Error("Workbook command owner is disposed.");
        return {result: this.#workbook.execute(captured)};
      });
      this.#submissionTail = started.then(() => undefined, () => undefined);
      return started.then(ticket => ticket.result);
    }
    return this.#enqueue(() => this.#workbook.execute(captured), true);
  }
  undo(): Promise<Outcome | null> { return this.#enqueue(() => this.#history.undo()); }
  redo(): Promise<Outcome | null> { return this.#enqueue(() => this.#history.redo()); }
  clearHistory(): Promise<void> { return this.#enqueue(() => this.#history.clear()); }
  history(): WorkbookHistoryReadModel { return this.#history.snapshot(); }
  subscribeHistory(listener: (state: WorkbookHistoryReadModel) => void): () => void { return this.#history.subscribe(listener); }
  dispose(): void {
    if (this.#disposed) return;
    this.#disposed = true;
    this.#history.dispose();
  }
  #enqueue<T>(operation: () => T | Promise<T>, releaseOnStart = false): Promise<T> {
    // Foreground edits remain completion-ordered. Validated background work may
    // start after the preceding edit starts, without waiting for its calculation.
    // Undo, redo and clearing are barriers for both kinds of later submission.
    const ready = Promise.all([this.#tail, this.#submissionTail]);
    let markStarted!: () => void;
    const started = new Promise<void>(resolve => {markStarted = resolve;});
    const result = ready.then(() => {
      try {
        if (this.#disposed) throw new Error("Workbook command owner is disposed.");
        return operation();
      } finally {markStarted();}
    });
    this.#tail = result.then(() => undefined, () => undefined);
    this.#submissionTail = releaseOnStart ? started : this.#tail;
    return result;
  }
}
