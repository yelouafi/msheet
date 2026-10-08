import type {WorkbookState} from "../model/workbook";
import type {Immutable} from "./owned-data";

/** Process-local worksheet lineage, separate from durable, rewindable IDs.
 * A capture from a discarded future must not follow a newly allocated sheet
 * merely because undo allowed its string ID to be reused. */
export type WorksheetCopyOrigins = ReadonlyMap<string, object>;
export class WorksheetCopyOriginStore {
  readonly #versions = new WeakMap<Immutable<WorkbookState>, WorksheetCopyOrigins>();
  constructor(initial: Immutable<WorkbookState>) {
    this.#versions.set(initial, new Map(initial.document.sheetOrder.map(id => [id, Object.freeze({})])));
  }
  read(state: Immutable<WorkbookState>): WorksheetCopyOrigins {
    const origins = this.#versions.get(state);
    if (!origins) throw new Error("Workbook version has no worksheet copy lineage.");
    return origins;
  }
  retain(before: Immutable<WorkbookState>, after: Immutable<WorkbookState>): void {
    if (this.#versions.has(after)) return;
    const previous = this.read(before);
    this.#versions.set(after, before.document.sheetOrder === after.document.sheetOrder ? previous
      : new Map(after.document.sheetOrder.map(id => [id, previous.get(id) ?? Object.freeze({})])));
  }
}
