import type { AuthoredWorkbook, AuthoredSheet, AuthoredCell } from "./model/workbook";
import type { CellShift } from "./internal/cell-shift";
import type { CellChange } from "./internal/cell-store";
import { ownData, type Immutable } from "./internal/owned-data";
import { reconcileCellChanges } from "./internal/reconcile-cell-changes";
import type { CalculationBudget } from "./model/calculation-limits";
import { prepareCellShiftSheetBase } from "./prepare-cell-shift-sheet-base";
import { prepareCellShiftCellReferences } from "./features/cell-shift-cell-references";

/** Private stage: relocates local cells and rewrites authored cell references
 * on every sheet. Rule, name, table, Pivot and object owners settle separately. */
export function prepareCellShiftWorkbookCells(document: Immutable<AuthoredWorkbook>, sheetId: string, shift: CellShift, budget: CalculationBudget) {
  const target = document.sheets[sheetId];
  if (!target) throw new TypeError("Missing cell shift worksheet.");
  const local = prepareCellShiftSheetBase(target, shift, budget);
  const sheets: Record<string, Immutable<AuthoredSheet>> = Object.create(null);
  const changes: Record<string, readonly CellChange<AuthoredCell>[]> = Object.create(null);
  for (const [id, source] of Object.entries(document.sheets)) {
    budget.charge("maxMaterializedCells", 1);
    const sheet = id === sheetId ? local.sheet : source;
    const references = prepareCellShiftCellReferences(sheet.cells, sheet.name, target, shift, budget);
    const final = reconcileCellChanges(source.cells, references.cells, [id === sheetId ? local.changes : [], references.changes], budget);
    if (final.changes.length) changes[id] = final.changes;
    sheets[id] = final.cells === sheet.cells ? sheet : ownData({...sheet, cells: final.cells});
  }
  return {document: ownData({...document, sheets}), changes: ownData(changes)};
}
