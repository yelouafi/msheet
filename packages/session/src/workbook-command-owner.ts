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
  #disposed = false;

  constructor(workbook: SessionWorkbookCommandPort<Command, Change, Outcome>, onListenerError: (error: unknown) => void, historyLimit = 50) {
    this.#workbook = workbook;
    this.#history = new WorkbookHistoryTimeline(workbook, onListenerError, historyLimit);
  }
  execute(command: Command): Promise<Outcome> { return this.#dispatch(command, false); }
  /** Release submission order after starting owner-validated background work.
   * Publication order still determines history; foreground operations stay serialized. */
  executeBackground(command: Command): Promise<Outcome> { return this.#dispatch(command, true); }
  #dispatch(command: Command, background: boolean): Promise<Outcome> {
    if (this.#disposed) return Promise.reject(new Error("Workbook command owner is disposed."));
    let captured: Command;
    // The cast restores the input-only port type; the owned graph is never
    // mutated here and the workbook accepts frozen command records.
    try { captured = ownData(command) as Command; }
    catch (error) { return Promise.reject(error); }
    return background
      ? this.#enqueue(() => ({result: this.#workbook.execute(captured)})).then(ticket => ticket.result)
      : this.#enqueue(() => this.#workbook.execute(captured));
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
  #enqueue<T>(operation: () => T | Promise<T>): Promise<T> {
    const result = this.#tail.then(() => {
      if (this.#disposed) throw new Error("Workbook command owner is disposed.");
      return operation();
    });
    this.#tail = result.then(() => undefined, () => undefined);
    return result;
  }
}
