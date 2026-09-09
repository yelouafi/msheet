import type {WorkbookState} from "./model/workbook";
import type {Immutable} from "./internal/owned-data";
import type {CalculationBudget} from "./model/calculation-limits";
import {CalculationLimitError} from "./model/calculation-limits";
import type {Preparation} from "./internal/command-coordinator";
import {prepareVisualObjectEdit} from "./prepare-visual-object-edit";
import {prepareSlicerCreation} from "./prepare-slicer-creation";

/** Duplicate an owned visual object through the same validation/allocation path
 * as creation. Slicer filters remain owned by the original object. */
export function prepareObjectDuplicate(state: Immutable<WorkbookState>, objectId: string, budget: CalculationBudget): Preparation<WorkbookState> {
  try {
    if (typeof objectId !== "string" || !Object.hasOwn(state.document.sheetObjects, objectId))
      return {status: "rejected", code: "missingObject", message: "The sheet object does not exist."};
    const source = state.document.sheetObjects[objectId];
    let zIndex = 1;
    for (const object of Object.values(state.document.sheetObjects)) {
      budget.charge("maxCellReads", 1);
      if (object.sheetId === source.sheetId) zIndex = Math.max(zIndex, object.zIndex + 1);
    }
    if (!Number.isSafeInteger(zIndex)) return {status: "rejected", code: "stackingExhausted", message: "Sheet object stacking order is exhausted."};
    const common = {sheetId: source.sheetId, name: `${source.name} Copy`, zIndex,
      anchor: {...source.anchor, offsetX: source.anchor.offsetX + 24, offsetY: source.anchor.offsetY + 24}};
    if (source.kind === "chart") return prepareVisualObjectEdit(state, {kind: "chart.create", definition: {...common,
      ...(source.chart === undefined ? {} : {chart: source.chart})}}, budget);
    if (source.kind === "image") return prepareVisualObjectEdit(state, {kind: "image.create", definition: {...common, image: source.image}}, budget);
    const {selectedMemberKeys: _selection, ...slicer} = source.slicer;
    return prepareSlicerCreation(state, {kind: "slicer.create", definition: {...common, slicer}}, budget);
  } catch (error) {
    if (error instanceof CalculationLimitError) return {status: "rejected", code: "calculationLimit", message: error.message};
    throw error;
  }
}
