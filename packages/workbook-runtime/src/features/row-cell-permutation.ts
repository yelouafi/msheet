import type { RectBounds } from "@msheet/core/bounds";
import { translateFormulaReferences } from "@msheet/formula-language";
import { CellEditor, readStoredCell, storedCellsInRange, type CellStore } from "../internal/cell-store";
import { equalData } from "../internal/equal-data";
import { prepareRowDestinations } from "../internal/row-permutation";
import type { Immutable } from "../internal/owned-data";
import type { AuthoredCell } from "../model/workbook";
import type { CalculationBudget } from "../model/calculation-limits";

/** Permute authored cells from an immutable source snapshot. Work scales with
 * rows and stored cells, never rectangle area; empty destinations are cleared. */
export function prepareRowCellPermutation(cells: CellStore<AuthoredCell>, bounds: Immutable<RectBounds>,
  sourceRows: readonly number[], budget: CalculationBudget) {
  const {topLeft, bottomRight} = bounds;
  const destinations = prepareRowDestinations(bounds, sourceRows, budget);
  const editor = new CellEditor<AuthoredCell>(cells);
  if (sourceRows.every((row, index) => row === topLeft.row + index)) return editor.finish();
  // Both traversals read the original persistent store. Clearing sources cannot
  // change the values subsequently installed at destination coordinates.
  for (const [row, col] of storedCellsInRange<AuthoredCell>(cells, topLeft.row, topLeft.col, bottomRight.row, bottomRight.col)) {
    budget.charge("maxCellReads", 1);
    if (destinations.get(row) !== row) editor.delete(row, col);
  }
  for (const [row, col, cell] of storedCellsInRange<AuthoredCell>(cells, topLeft.row, topLeft.col, bottomRight.row, bottomRight.col)) {
    budget.charge("maxCellReads", 1);
    const destination = destinations.get(row)!;
    if (destination === row) continue;
    budget.charge("maxMaterializedCells", 1);
    const content = cell.content;
    const formula = content.kind === "formula" ? translateFormulaReferences(content.formula, destination - row, 0) : undefined;
    const next = content.kind === "formula" && formula !== content.formula ? {...cell, content: {kind: "formula" as const, formula: formula!}} : cell;
    const previous = readStoredCell<AuthoredCell>(cells, destination, col);
    editor.set(destination, col, previous.present && equalData(previous.value, next) ? previous.value : next);
  }
  return editor.finish();
}
