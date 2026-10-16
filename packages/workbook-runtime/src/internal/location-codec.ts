import {MAX_SHEET_COUNT, packWorkbookCellKey, workbookCellKeySheet, workbookCellKeyCell, cellKeyRow, cellKeyCol,
  type WorkbookCellKey} from "@msheet/core/cell-address";

export interface Location {readonly sheetId: string; readonly row: number; readonly col: number}
export type LocationKey = WorkbookCellKey;

/** Catalog-scoped worksheet ordinals plus pure coordinate arithmetic. No cell
 * registration or cache: a local edit retains only the worksheet dictionary. */
export class LocationCodec {
  readonly #sheets: readonly string[];
  readonly #ordinals: ReadonlyMap<string, number>;
  constructor(sheetIds: readonly string[]) {
    if (sheetIds.length > MAX_SHEET_COUNT) throw new RangeError("Worksheet catalog exceeds packed key capacity.");
    this.#sheets = Object.freeze([...sheetIds]);
    this.#ordinals = new Map(this.#sheets.map((id, ordinal) => [id, ordinal]));
    if (this.#ordinals.size !== this.#sheets.length) throw new TypeError("Duplicate worksheet identity.");
  }
  hasSheet(sheetId: string): boolean {return this.#ordinals.has(sheetId);}
  key(location: Location): LocationKey {
    const ordinal = this.#ordinals.get(location.sheetId);
    if (ordinal === undefined) throw new RangeError("Unknown worksheet identity.");
    return packWorkbookCellKey(ordinal, location.row, location.col);
  }
  location(key: LocationKey): Location {
    const ordinal = workbookCellKeySheet(key), sheetId = this.#sheets[ordinal];
    if (sheetId === undefined) throw new RangeError("Unknown worksheet ordinal.");
    const cell = workbookCellKeyCell(key);
    return {sheetId, row: cellKeyRow(cell), col: cellKeyCol(cell)};
  }
  compare(a: LocationKey, b: LocationKey): number {
    const firstSheet = this.#sheets[workbookCellKeySheet(a)], secondSheet = this.#sheets[workbookCellKeySheet(b)];
    if (firstSheet === undefined || secondSheet === undefined) throw new RangeError("Unknown worksheet ordinal.");
    const first = workbookCellKeyCell(a), second = workbookCellKeyCell(b);
    return (firstSheet < secondSheet ? -1 : firstSheet > secondSheet ? 1 : 0)
      || cellKeyRow(first) - cellKeyRow(second) || cellKeyCol(first) - cellKeyCol(second);
  }
}
