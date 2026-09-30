import {ownData} from "@msheet/core/owned-data";
import type {WorkbookCommandOutcome} from "@msheet/workbook-runtime";

export interface WorkbookSlicerCommandFeedbackReadModel {
  readonly objectId: string;
  readonly pendingCommandCount: number;
  readonly lastError: {readonly code: string; readonly message: string} | null;
}

/** Transient command feedback belongs to the initiating object, never its report.
 * Tokens prevent an older completion from replacing a newer command's feedback. */
export class WorkbookSlicerCommandFeedback {
  readonly #entries = new Map<string, {pending: number; latest: object; error: WorkbookSlicerCommandFeedbackReadModel["lastError"]}>();
  #snapshot: readonly WorkbookSlicerCommandFeedbackReadModel[] = Object.freeze([]);
  constructor(readonly exists: (objectId: string) => boolean, readonly publish: () => void) {}
  read(): readonly WorkbookSlicerCommandFeedbackReadModel[] {return this.#snapshot;}
  reconcile(): void {
    let changed = false;
    for (const id of this.#entries.keys()) if (!this.exists(id)) {this.#entries.delete(id); changed = true;}
    if (changed) this.#capture();
  }
  clear(): void {this.#entries.clear(); this.#capture();}
  async execute(objectId: string, submit: () => Promise<WorkbookCommandOutcome>): Promise<WorkbookCommandOutcome> {
    if (!this.exists(objectId)) return submit();
    const token = {}, entry = this.#entries.get(objectId) ?? {pending: 0, latest: token, error: null};
    entry.pending++; entry.latest = token; entry.error = null;
    this.#entries.set(objectId, entry);
    const finish = (error: WorkbookSlicerCommandFeedbackReadModel["lastError"]) => {
      // Deleted/restored objects and disposed sessions must not inherit late feedback.
      if (this.#entries.get(objectId) !== entry) return;
      entry.pending--;
      if (entry.latest === token) entry.error = error;
      if (!entry.pending && !entry.error) this.#entries.delete(objectId);
      this.#capture(); this.publish();
    };
    try {
      // Admit/capture input before notifying listeners that may submit another command.
      const pending = submit();
      this.#capture(); this.publish();
      const outcome = await pending;
      finish(outcome.status === "rejected" && outcome.code !== "canceled" ? {code: outcome.code, message: outcome.message} : null);
      return outcome;
    } catch (error) {
      finish({code: "commandFailed", message: error instanceof Error ? error.message : String(error)});
      throw error;
    }
  }
  #capture(): void {
    this.#snapshot = ownData([...this.#entries].map(([objectId, entry]) => ({objectId, pendingCommandCount: entry.pending, lastError: entry.error})));
  }
}
