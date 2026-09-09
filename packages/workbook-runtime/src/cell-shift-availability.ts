import type {WorkbookCommand} from "./commands";
import type {Immutable} from "./internal/owned-data";
import {ownData} from "./internal/owned-data";
import type {Version} from "./internal/version-store";
import type {WorkbookState} from "./model/workbook";
import type {prepareAuthoredCommandBackground} from "./prepare-authored-command-background";

export type WorkbookCellShiftQuery = Omit<Extract<WorkbookCommand, {kind: "range.shiftCells"}>, "kind">;
export type WorkbookCellShiftAvailability =
  | {readonly status: "available"; readonly revision: number}
  | {readonly status: "unavailable"; readonly revision: number; readonly code: string; readonly message: string}
  | {readonly status: "stale" | "canceled"; readonly revision: number};
type Preparation = ReturnType<typeof prepareAuthoredCommandBackground>;
type Entry = {
  readonly result: Promise<WorkbookCellShiftAvailability>;
  readonly resolve: (result: WorkbookCellShiftAvailability) => void;
  readonly base: Version<WorkbookState>;
  settled: boolean;
  cancel?: () => void;
};

/** Read-only preparation. Candidates never reach a version store or history.
 * Cache only the current version and bound both retained and pending queries. */
export class CellShiftAvailability {
  readonly #entries = new Map<string, Entry>();
  #disposed = false;
  constructor(readonly read: () => Version<WorkbookState>,
    readonly prepare: (base: Version<WorkbookState>, command: Immutable<WorkbookCommand>) => Preparation) {}

  check(query: WorkbookCellShiftQuery): Promise<WorkbookCellShiftAvailability> {
    const base = this.read();
    if (this.#disposed) return Promise.resolve(Object.freeze({status: "canceled", revision: base.revision}));
    let command: Immutable<WorkbookCommand>, key: string;
    try {
      const input = ownData(query);
      command = ownData({kind: "range.shiftCells", sheetId: input.sheetId, axis: input.axis,
        operation: input.operation, range: input.range});
      key = JSON.stringify(command);
    } catch (error) {
      return Promise.resolve(Object.freeze({status: "unavailable", revision: base.revision,
        code: "invalidCellShift", message: error instanceof Error ? error.message : "Invalid cell shift query."}));
    }
    const existing = this.#entries.get(key);
    if (existing?.base === base) return existing.result;
    if ([...this.#entries.values()].some(entry => entry.base !== base)) this.invalidate();
    // Eviction cancels unfinished work as well as dropping cached results.
    if (this.#entries.size >= 32) {
      const [oldKey, old] = this.#entries.entries().next().value!;
      this.#entries.delete(oldKey); this.#cancel(old, "canceled");
    }
    let resolve!: Entry["resolve"];
    const result = new Promise<WorkbookCellShiftAvailability>(settle => {resolve = settle;});
    const entry: Entry = {result, resolve, base, settled: false};
    this.#entries.set(key, entry);
    // The call itself never starts preparation inside a consumer render/read.
    void Promise.resolve().then(async () => {
      if (entry.settled) return;
      try {
        let prepared = this.prepare(base, command);
        if (prepared.status === "pending") {
          entry.cancel = prepared.cancel;
          if (entry.settled) {
            const completion = prepared.result;
            try {prepared.cancel();} catch { /* Already canceled by the owner. */ }
            void completion.catch(() => {});
            return;
          }
          prepared = await prepared.result;
        }
        if (entry.settled) return;
        if (base !== this.read()) {this.#finish(entry, {status: "stale", revision: base.revision}); return;}
        if (prepared.status === "prepared" || prepared.status === "unchanged")
          this.#finish(entry, {status: "available", revision: base.revision});
        else this.#finish(entry, {status: "unavailable", revision: base.revision, code: prepared.code, message: prepared.message});
      } catch (error) {
        // Transient planning failures must be retryable, never a cached denial.
        if (this.#entries.get(key) === entry) this.#entries.delete(key);
        this.#finish(entry, {status: "unavailable", revision: base.revision, code: "cellShiftPlanningFailed",
          message: error instanceof Error ? error.message : "Cell shift planning failed."});
      }
    });
    return result;
  }

  invalidate() {
    for (const entry of this.#entries.values()) this.#cancel(entry, "stale");
    this.#entries.clear();
  }
  dispose() {
    this.#disposed = true;
    for (const entry of this.#entries.values()) this.#cancel(entry, "canceled");
    this.#entries.clear();
  }
  #finish(entry: Entry, result: WorkbookCellShiftAvailability) {
    if (entry.settled) return;
    entry.settled = true; entry.cancel = undefined;
    entry.resolve(Object.freeze(result));
  }
  #cancel(entry: Entry, status: "stale" | "canceled") {
    const cancel = entry.cancel;
    this.#finish(entry, {status, revision: entry.base.revision});
    try {cancel?.();} catch { /* Cancellation cannot change workbook authority. */ }
  }
}
