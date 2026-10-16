import {packCellKey, type CellKey} from "@msheet/core/cell-address";
import type {RectBounds} from "@msheet/core/bounds";
import {CellEditor, storedCellsInRange, type CellStore} from "../internal/cell-store";
import type {Immutable} from "../internal/owned-data";
import type {CalculationBudget} from "../model/calculation-limits";
import {storeValue, type StoredValue} from "../model/value";
import {readCandidateCell} from "./candidate-cell";

/** Copy-time values include spill children even when ordinary paste recreates
 * those children by copying their formula anchor. Missing records mean blank. */
export function captureRangeValues(input: Parameters<typeof readCandidateCell>[0], bounds: Immutable<RectBounds>, budget: CalculationBudget) {
  const coordinates = new Map<CellKey, {row: number; col: number}>();
  for (const store of [input.cells, input.calculated, input.generated?.cells ?? null]) {
    for (const [row, col] of storedCellsInRange<unknown>(store as CellStore<unknown>, bounds.topLeft.row, bounds.topLeft.col, bounds.bottomRight.row, bounds.bottomRight.col,
      () => budget.charge("maxCellReads", 1))) {
      budget.charge("maxMaterializedCells", 1); coordinates.set(packCellKey(row, col), {row, col});
    }
  }
  const values = new CellEditor<StoredValue>(null);
  for (const {row, col} of coordinates.values()) {
    const cell = readCandidateCell(input, row, col, budget);
    if (cell?.value !== undefined && cell.value !== null) {
      budget.charge("maxMaterializedCells", 1); values.set(row, col, storeValue(cell.value));
    }
  }
  return values.finish().cells;
}
