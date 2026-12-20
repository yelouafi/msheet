import {ownData} from "@msheet/core/owned-data";
import type {WorkbookCommit, WorkbookCommandOutcome, WorkbookSnapshot} from "@msheet/workbook-runtime";
import type {WorkbookPivotEditorCommand} from "./workbook-pivot-editor";

type Lane = {tail: Promise<void>; expected: WorkbookSnapshot; count: number; canceled: boolean};
/** Rebase rapid semantic edits only across this lane's own completed publications.
 * Any intervening ordinary workbook publication retains the normal stale-command guard. */
export class WorkbookPivotCommandQueue {
  readonly #transparentSuccessors = new WeakMap<WorkbookSnapshot, WorkbookSnapshot>();
  readonly #lanes = new Map<string, Lane>();
  constructor(readonly read: () => WorkbookSnapshot) {}
  execute(command: WorkbookPivotEditorCommand, dispatch: (command: WorkbookPivotEditorCommand) => Promise<WorkbookCommandOutcome>): Promise<WorkbookCommandOutcome> {
    const captured = ownData(command), snapshot = this.read();
    const stale = (): WorkbookCommandOutcome => ({status: "rejected", code: "staleRevision", message: "The workbook changed before this PivotTable edit could be applied."});
    if (captured.expectedRevision !== snapshot.revision) return Promise.resolve(stale());
    let lane = this.#lanes.get(captured.pivotId);
    if (!lane) {
      lane = {tail: Promise.resolve(), expected: snapshot, count: 0, canceled: false};
      this.#lanes.set(captured.pivotId, lane);
    }
    const current = lane; current.count++;
    const result = current.tail.then(async () => {
      if (current.canceled) return {status: "rejected" as const, code: "canceled", message: "The queued PivotTable edit was canceled."};
      if (this.read() !== current.expected) return stale();
      const outcome = await dispatch({...captured, expectedRevision: current.expected.revision});
      if (outcome.status === "committed" && outcome.commit.before === current.expected) current.expected = this.#afterTransparent(outcome.commit.after);
      else if (outcome.status === "unchanged") current.expected = this.#afterTransparent(outcome.snapshot);
      return outcome;
    });
    current.tail = result.then(() => undefined, () => undefined);
    return result.finally(() => {
      current.count--;
      if (!current.count && this.#lanes.get(captured.pivotId) === current) this.#lanes.delete(captured.pivotId);
    });
  }
  /** Presentation-only publications preserve every admitted lane's semantic base. */
  acceptHistoryTransparentCommit(commit: WorkbookCommit): void {
    if (!commit.historyTransparent) return;
    this.#transparentSuccessors.set(commit.before, commit.after);
    for (const pending of this.#lanes.values()) if (pending.expected === commit.before) pending.expected = commit.after;
  }
  #afterTransparent(snapshot: WorkbookSnapshot): WorkbookSnapshot {
    let next: WorkbookSnapshot | undefined;
    while ((next = this.#transparentSuccessors.get(snapshot))) snapshot = next;
    return snapshot;
  }
  cancel(): boolean {
    const pending = this.#lanes.size > 0;
    for (const lane of this.#lanes.values()) lane.canceled = true;
    this.#lanes.clear();
    return pending;
  }
}
