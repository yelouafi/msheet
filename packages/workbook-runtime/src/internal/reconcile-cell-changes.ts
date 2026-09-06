import { CellEditor, readStoredCell, type CellChange, type CellStore } from "./cell-store";
import { equalData } from "./equal-data";
import type { CalculationBudget } from "../model/calculation-limits";

/** Intermediate effects identify touched coordinates only. Original and final
 * storage are authoritative for the composed change and its history payload. */
export function reconcileCellChanges<T>(before: CellStore<T>, after: CellStore<T>,
  participants: readonly (readonly CellChange<T>[])[], budget: CalculationBudget) {
  const editor = new CellEditor<T>(before), seen = new Set<string>();
  for (const changes of participants) for (const {row, col} of changes) {
    budget.charge("maxCellReads", 1);
    const key = `${row}:${col}`;
    if (seen.has(key)) continue;
    budget.charge("maxMaterializedCells", 1); seen.add(key);
    const original = readStoredCell<T>(before, row, col), final = readStoredCell<T>(after, row, col);
    if (equalData(original, final)) continue;
    if (final.present) editor.set(row, col, final.value); else editor.delete(row, col);
  }
  return editor.finish();
}
