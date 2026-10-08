import type { AuthoredSheet, WorkbookState } from "./model/workbook";
import type { FormulaFunctionRegistryReadView } from "@msheet/formula-language";
import type { CellShift } from "./internal/cell-shift";
import { ownData, type Immutable } from "./internal/owned-data";
import type { CalculationBudget } from "./model/calculation-limits";
import { prepareCellShiftWorkbookPivots } from "./prepare-cell-shift-workbook-pivots";
import { prepareCellShiftValidationRules } from "./features/cell-shift-validation-rules";
import { prepareCellShiftConditionalFormats } from "./features/cell-shift-conditional-formats";

/** Private preparation through rules. Names, objects, calculation, validation
 * receipts and publication still belong to the complete root transaction. */
export function prepareCellShiftWorkbookRules(state: Immutable<WorkbookState>, sheetId: string,
  shift: CellShift, nextTableColumn: number, nextPivotField: number, budget: CalculationBudget, registry?: FormulaFunctionRegistryReadView) {
  const prepared = prepareCellShiftWorkbookPivots(state, sheetId, shift, nextTableColumn, nextPivotField, budget, registry);
  const targetSheet = prepared.document.sheets[sheetId], target = {id: targetSheet.id, name: targetSheet.name};
  const sheets: Record<string, Immutable<AuthoredSheet>> = Object.create(null);
  for (const [id, sheet] of Object.entries(prepared.document.sheets)) {
    budget.charge("maxMaterializedCells", 1);
    const host = {id: sheet.id, name: sheet.name};
    const dataValidationRules = prepareCellShiftValidationRules(sheet.dataValidationRules, host, target, shift, budget, registry);
    const conditionalFormats = prepareCellShiftConditionalFormats(sheet.conditionalFormats, host, target, shift,
      state.document.pivotTables, prepared.document.pivotTables, budget, registry);
    sheets[id] = dataValidationRules === sheet.dataValidationRules && conditionalFormats === sheet.conditionalFormats ? sheet
      : ownData({...sheet, ...(dataValidationRules === undefined ? {} : {dataValidationRules}),
        ...(conditionalFormats === undefined ? {} : {conditionalFormats})});
  }
  return {...prepared, document: ownData({...prepared.document, sheets})};
}
