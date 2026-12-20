import {ownData} from "@msheet/core/owned-data";
import type {WorkbookCommit, WorkbookCommandOutcome, WorkbookSnapshot} from "@msheet/workbook-runtime";

type Ticket = {sources: readonly string[]; expected: WorkbookSnapshot; canceled: boolean};
/** Selections and explicit refreshes sharing a source execute in submission order.
 * This queue's own contiguous commits and history-transparent commits may advance an admitted descriptor. */
export class WorkbookSlicerCommandQueue {
  readonly #transparentSuccessors = new WeakMap<WorkbookSnapshot, WorkbookSnapshot>();
  readonly #tails = new Map<string, Promise<void>>();
  readonly #tickets = new Set<Ticket>();
  #sources: readonly string[] = Object.freeze([]);
  constructor(readonly read: () => WorkbookSnapshot, readonly publish: () => void) {}
  pendingSources(): readonly string[] {return this.#sources;}
  execute<T extends {readonly expectedRevision: number}>(command: T, sourceIds: readonly string[], dispatch: (command: T) => Promise<WorkbookCommandOutcome>): Promise<WorkbookCommandOutcome> {
    const captured = ownData(command), snapshot = this.read();
    const stale = (): WorkbookCommandOutcome => ({status: "rejected", code: "staleRevision", message: "The workbook changed before this slicer or refresh command could be applied."});
    if (captured.expectedRevision !== snapshot.revision) return Promise.resolve(stale());
    const sources = [...new Set(sourceIds)], ticket = {sources, expected: snapshot, canceled: false};
    const ready = Promise.all(sources.map(id => this.#tails.get(id)));
    this.#tickets.add(ticket);
    const result = ready.then(async (): Promise<WorkbookCommandOutcome> => {
      if (ticket.canceled) return {status: "rejected", code: "canceled", message: "The queued slicer or refresh command was canceled."};
      if (this.read() !== ticket.expected) return stale();
      // Captured descriptors remain input-only; dispatch owns its admission copy.
      const outcome = await dispatch({...captured, expectedRevision: ticket.expected.revision} as T);
      if (outcome.status === "committed") {
        for (const waiting of this.#tickets) if (waiting.expected === outcome.commit.before) waiting.expected = this.#afterTransparent(outcome.commit.after);
      }
      return outcome;
    });
    const tail = result.then(() => undefined, () => undefined);
    for (const id of sources) this.#tails.set(id, tail);
    this.#capture(); this.publish();
    return result.finally(() => {
      this.#tickets.delete(ticket);
      for (const id of sources) if (this.#tails.get(id) === tail) this.#tails.delete(id);
      this.#capture(); this.publish();
    });
  }
  /** Presentation-only publications preserve every admitted lane's semantic base. */
  acceptHistoryTransparentCommit(commit: WorkbookCommit): void {
    if (!commit.historyTransparent) return;
    this.#transparentSuccessors.set(commit.before, commit.after);
    for (const pending of this.#tickets) if (pending.expected === commit.before) pending.expected = commit.after;
  }
  #afterTransparent(snapshot: WorkbookSnapshot): WorkbookSnapshot {
    let next: WorkbookSnapshot | undefined;
    while ((next = this.#transparentSuccessors.get(snapshot))) snapshot = next;
    return snapshot;
  }
  cancel(): boolean {
    const pending = this.#tickets.size > 0;
    for (const ticket of this.#tickets) ticket.canceled = true;
    this.#tickets.clear(); this.#tails.clear(); this.#capture();
    // The caller publishes alongside runtime cancellation/history/disposal.
    return pending;
  }
  #capture(): void {this.#sources = Object.freeze([...new Set([...this.#tickets].flatMap(ticket => ticket.sources))]);}
}
