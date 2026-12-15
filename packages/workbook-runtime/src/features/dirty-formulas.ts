import { intersectingReads, type ReadIndex } from "../internal/read-index";
import type { CalculationRangeRead } from "../model/calculation-dependencies";
import type { CellStore } from "../internal/cell-store";
import { readStoredCell, storedCells } from "../internal/cell-store";
import type { CalculatedCell } from "../model/workbook";
import {type Location, type LocationKey, type LocationCodec} from "../internal/location-codec";

/** Query the committed persistent read index to propagate dirty formulas. */
export function createDirtyFormulaSelection(input: {
  readonly locations: LocationCodec;
  readonly readIndex: ReadIndex;
  readonly volatileFormulas: Readonly<Record<string, CellStore<true>>>;
  readonly cells: Readonly<Record<string, CellStore<CalculatedCell>>>;
  readonly sheetName: (id: string) => string;
}) {
  const dirty = new Set<LocationKey>();
  const pending: CalculationRangeRead[] = [];
  function include(location: Location) {
    const key = input.locations.key(location);
    if (dirty.has(key)) return;
    dirty.add(key);
    const cell = readStoredCell<CalculatedCell>(input.cells[location.sheetId] ?? null, location.row, location.col);
    const spill = cell.present && cell.value.spill?.kind === "anchor" ? cell.value.spill : undefined;
    pending.push({ sheet: input.sheetName(location.sheetId).toUpperCase(), top: location.row, left: location.col,
      bottom: location.row + (spill?.height ?? 1) - 1, right: location.col + (spill?.width ?? 1) - 1 });
  }
  function query(range: CalculationRangeRead, inputs: boolean) {
    const sheet = range.sheet.toUpperCase();
    const root = Object.hasOwn(input.readIndex, sheet) ? input.readIndex[sheet] : null;
    for (const entry of intersectingReads(root, range)) if (inputs || entry.kind !== "inputs") include(entry.owner);
  }

  function drain() { while (pending.length) query(pending.pop()!, false); }
  function invalidate(range: CalculationRangeRead, authored: boolean) { query(range, authored); drain(); }
  for (const [sheetId, store] of Object.entries(input.volatileFormulas)) for (const [row, col] of storedCells(store)) include({ sheetId, row, col });
  drain();
  return { dirty, include: (location: Location) => { include(location); drain(); }, invalidate };
}
