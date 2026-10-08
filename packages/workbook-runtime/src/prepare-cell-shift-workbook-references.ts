import type { WorkbookState } from "./model/workbook";
import type { FormulaFunctionRegistryReadView } from "@msheet/formula-language";
import type { CellShift } from "./internal/cell-shift";
import { ownData, type Immutable } from "./internal/owned-data";
import type { CalculationBudget } from "./model/calculation-limits";
import { prepareCellShiftWorkbookRules } from "./prepare-cell-shift-workbook-rules";
import { prepareCellShiftNames } from "./features/cell-shift-names";
import { prepareCellShiftObjectAnchors } from "./features/cell-shift-object-anchors";
import { prepareCellShiftChartReferences } from "./features/cell-shift-chart-references";
import { prepareChartNameSources } from "./features/chart-name-sources";

/** Authored reference owners compose before calculation, protection, semantic
 * preflight and validation receipts permit publication of the complete edit. */
export function prepareCellShiftWorkbookReferences(state: Immutable<WorkbookState>, sheetId: string,
  shift: CellShift, nextTableColumn: number, nextPivotField: number, budget: CalculationBudget, registry?: FormulaFunctionRegistryReadView) {
  const prepared = prepareCellShiftWorkbookRules(state, sheetId, shift, nextTableColumn, nextPivotField, budget, registry);
  const namedRanges = prepareCellShiftNames(prepared.document.namedRanges, prepared.document.sheets, sheetId, shift, budget);
  const anchors = prepareCellShiftObjectAnchors(prepared.document.sheetObjects, sheetId, shift, budget);
  const references = prepareCellShiftChartReferences(anchors.objects, sheetId, shift, budget);
  const sheetObjects = prepareChartNameSources(references, namedRanges, budget);
  budget.charge("maxMaterializedCells", prepared.removedObjectIds.length + anchors.removedObjectIds.length);
  return {...prepared, document: ownData({...prepared.document, namedRanges, sheetObjects}),
    removedObjectIds: ownData([...prepared.removedObjectIds, ...anchors.removedObjectIds])};
}
