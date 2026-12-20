export interface HistoryTimelineCommit<Change> {
  readonly history: Change;
  readonly historyTransparent?: true;
  readonly historyRefresh?: Change;
  readonly origin: {readonly kind: "command"}
    | {readonly kind: "restore"; readonly change: Change; readonly direction: "undo" | "redo"};
}
export interface HistoryTimelineWorkbook<Change, Outcome> {
  subscribe(listener: (commit: HistoryTimelineCommit<Change>) => void): () => void;
  composeHistory?(steps: readonly {readonly change: Change; readonly direction: "undo" | "redo"}[]): Change | null;
  restore(change: Change, direction: "undo" | "redo"): Promise<Outcome>;
}
export interface WorkbookHistoryReadModel {
  readonly undoDepth: number;
  readonly redoDepth: number;
}

/** Session owns ordering and retention; workbook owns exact restoration.
 * Every timeline movement is driven by publication, never promise completion.
 * This port accepts the replacement runtime without exposing its state store. */
export class WorkbookHistoryTimeline<Change, Outcome> {
  readonly #workbook: HistoryTimelineWorkbook<Change, Outcome>;
  readonly #onListenerError: (error: unknown) => void;
  readonly #limit: number;
  readonly #unsubscribe: () => void;
  #undo: Change[] = [];
  #redo: Change[] = [];
  #snapshot: WorkbookHistoryReadModel = Object.freeze({undoDepth: 0, redoDepth: 0});
  #listeners = new Set<(state: WorkbookHistoryReadModel) => void>();
  #tail: Promise<void> = Promise.resolve();
  #disposed = false;
  #generation = 0;
  #ordinaryPublications = 0;

  constructor(workbook: HistoryTimelineWorkbook<Change, Outcome>, onListenerError: (error: unknown) => void, limit = 50) {
    if (!Number.isSafeInteger(limit) || limit < 1) throw new RangeError("Expected a positive history limit.");
    if (typeof onListenerError !== "function") throw new TypeError("Expected a history observer error reporter.");
    this.#workbook = workbook;
    this.#onListenerError = onListenerError;
    this.#limit = limit;
    this.#unsubscribe = workbook.subscribe(commit => this.#accept(commit));
  }

  snapshot(): WorkbookHistoryReadModel { return this.#snapshot; }
  subscribe(listener: (state: WorkbookHistoryReadModel) => void): () => void {
    if (this.#disposed) throw new Error("History timeline is disposed.");
    this.#listeners.add(listener);
    return () => { this.#listeners.delete(listener); };
  }
  undo(): Promise<Outcome | null> { return this.#restore("undo"); }
  redo(): Promise<Outcome | null> { return this.#restore("redo"); }
  /** Discard known history and cancel requests not yet dispatched to workbook.
   * An already dispatched restoration remains owned by the workbook queue. */
  clear(): void {
    if (this.#disposed) throw new Error("History timeline is disposed.");
    this.#generation++;
    this.#undo = []; this.#redo = [];
    this.#notify();
  }
  dispose(): void {
    if (this.#disposed) return;
    this.#disposed = true;
    this.#unsubscribe();
    this.#listeners.clear();
    this.#undo = []; this.#redo = [];
    this.#snapshot = Object.freeze({undoDepth: 0, redoDepth: 0});
  }

  #restore(direction: "undo" | "redo"): Promise<Outcome | null> {
    const generation = this.#generation;
    const result = this.#tail.then(async () => {
      if (this.#disposed) throw new Error("History timeline is disposed.");
      if (generation !== this.#generation) return null;
      const ordinary = this.#ordinaryPublications;
      for (;;) {
        const stack = direction === "undo" ? this.#undo : this.#redo;
        if (!stack.length) return null;
        const change = stack[stack.length - 1];
        const outcome = await this.#workbook.restore(change, direction);
        // A transparent publication can recompose the head during measurement.
        // Retry only that same request; ordinary publications retain stale guards.
        if (!this.#disposed && generation === this.#generation && ordinary === this.#ordinaryPublications
          && stack[stack.length - 1] !== change && typeof outcome === "object" && outcome !== null
          && "status" in outcome && outcome.status === "rejected" && "code" in outcome && outcome.code === "stale") continue;
        return outcome;
      }
    });
    // Resolve the head at execution time so concurrent undo requests consume
    // successive entries. A rejected operation must not poison later requests.
    this.#tail = result.then(() => undefined, () => undefined);
    return result;
  }

  #accept(commit: HistoryTimelineCommit<Change>): void {
    if (this.#disposed) return;
    if (commit.historyTransparent) {
      if (this.#refreshBoundary(commit.history)) this.#notify();
      return;
    }
    this.#ordinaryPublications++;
    if (commit.origin.kind === "command") {
      this.#undo.push(commit.history);
      if (this.#undo.length > this.#limit) this.#undo.shift();
      this.#redo = [];
    } else {
      const from = commit.origin.direction === "undo" ? this.#undo : this.#redo;
      const to = commit.origin.direction === "undo" ? this.#redo : this.#undo;
      if (from.length && from[from.length - 1] === commit.origin.change) {
        to.push(from.pop()!);
      } else {
        // An external restoration outside this timeline breaks its known chain.
        // Keep the workbook result, but never offer stale history entries.
        this.#undo = []; this.#redo = [];
      }
    }
    if (commit.historyRefresh) this.#refreshBoundary(commit.historyRefresh);
    this.#notify();
  }
  #refreshBoundary(refresh: Change): boolean {
    // Preserve both adjacent branches. A refresh after undo must compensate
    // its own transition before replaying the previously available redo.
    try {
      const compose = this.#workbook.composeHistory;
      if ((this.#undo.length || this.#redo.length) && !compose) throw new Error("History refresh requires composition support.");
      const undo = this.#undo.length ? compose!.call(this.#workbook, [
        {change: this.#undo[this.#undo.length - 1], direction: "redo"}, {change: refresh, direction: "redo"},
      ]) : undefined;
      const redo = this.#redo.length ? compose!.call(this.#workbook, [
        {change: refresh, direction: "undo"}, {change: this.#redo[this.#redo.length - 1], direction: "redo"},
      ]) : undefined;
      if (undo === null || redo === null) throw new Error("History refresh does not connect to the current timeline.");
      if (undo !== undefined) this.#undo[this.#undo.length - 1] = undo;
      if (redo !== undefined) this.#redo[this.#redo.length - 1] = redo;
    } catch (error) {
      // Never continue offering capabilities known to be stale after a host
      // refresh, including for custom ports that cannot compose history.
      this.#undo = []; this.#redo = [];
      try {this.#onListenerError(error);} catch { /* Reporting cannot undo publication. */ }
      return true;
    }
    return false;
  }
  #notify(): void {
    const snapshot = Object.freeze({undoDepth: this.#undo.length, redoDepth: this.#redo.length});
    this.#snapshot = snapshot;
    for (const listener of [...this.#listeners]) {
      try { listener(snapshot); }
      catch (error) { try { this.#onListenerError(error); } catch { /* Reporting cannot alter history. */ } }
    }
  }
}
