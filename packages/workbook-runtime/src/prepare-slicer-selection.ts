import {readEnvironmentNumeric} from "./formula-environment";
import { runPivotCalculationPlan, type PivotCalculationPlan } from "./internal/pivot-calculation-plan";
import type { WorkbookCommand } from "./commands";
import type { AuthoredPivot, WorkbookState } from "./model/workbook";
import type { FormulaFunctionRegistryReadView } from "@msheet/formula-language";
import type { Preparation } from "./internal/command-coordinator";
import { ownData, type Immutable } from "./internal/owned-data";
import { equalData } from "./internal/equal-data";
import { CalculationLimitError, type CalculationBudget, type CalculationLimits } from "./model/calculation-limits";
import { prepareSlicerSelection } from "./features/slicer-selection";
import {planPivotDefinitionCalculation, type PivotDefinitionCalculationPreparation} from "./prepare-pivot-definition-calculation";

export function prepareSlicerSelectionCommand(...args: Parameters<typeof planSlicerSelectionCommand>): Preparation<WorkbookState> {
  return runPivotCalculationPlan(planSlicerSelectionCommand(...args));
}

export function* planSlicerSelectionCommand(base: Immutable<WorkbookState>, state: Immutable<WorkbookState>,
  command: Immutable<Extract<WorkbookCommand, {kind: "slicer.setSelection"}>>, registry: FormulaFunctionRegistryReadView,
  limits: CalculationLimits, now: Date, budget: CalculationBudget): PivotCalculationPlan<PivotDefinitionCalculationPreparation> {
  try {
    const {document} = state;
    if (typeof command.objectId !== "string" || !Object.hasOwn(document.sheetObjects, command.objectId)) throw new TypeError("Slicer does not exist.");
    const object = document.sheetObjects[command.objectId];
    if (object.kind !== "slicer") throw new TypeError("Object is not a slicer.");
    const denied = {status: "rejected", code: "worksheetProtected", message: "Worksheet protection prevents changing this slicer selection."} as const;
    const protection = document.sheets[object.sheetId].protection;
    if (protection && !protection.permissions.editObjects) return denied;
    const selection = prepareSlicerSelection(command.values, budget, readEnvironmentNumeric(registry));
    const {selectedMemberKeys: _keys, ...rest} = object.slicer;
    const slicer = selection ? ownData({...rest, selectedMemberKeys: selection.keys}) : ownData(rest);
    const changed: Record<string, Immutable<AuthoredPivot>> = Object.create(null), refreshIds: string[] = [];
    for (const id of object.slicer.pivotTableIds) {
      budget.charge("maxCellReads", 1);
      const pivot = Object.hasOwn(document.pivotTables, id) ? document.pivotTables[id] : undefined;
      if (!pivot || pivot.sourceId !== object.slicer.sourceId) throw new TypeError("Invalid slicer connection.");
      const protection = document.sheets[pivot.sheetId].protection;
      if (protection && !protection.permissions.pivotTables) return denied;
      budget.charge("maxMaterializedCells", pivot.definition.filters.length + 1);
      for (const filter of pivot.definition.filters) {
        budget.charge("maxCellReads", 1);
        if (filter.id === `pivot-slicer-filter:${object.id}` && (filter.kind !== "slicerItems" || filter.slicerId !== object.id))
          throw new TypeError("Slicer filter identity conflicts with another filter.");
      }
      const filters = pivot.definition.filters.filter(filter => filter.kind !== "slicerItems" || filter.slicerId !== object.id);
      const position = pivot.definition.filters.findIndex(filter => filter.kind === "slicerItems" && filter.slicerId === object.id);
      if (selection) filters.splice(position < 0 ? filters.length : position, 0, ownData({id: `pivot-slicer-filter:${object.id}`, kind: "slicerItems", slicerId: object.id,
        fieldId: object.slicer.fieldId, mode: "include", items: selection.items}));
      if (equalData(filters, pivot.definition.filters)) continue;
      changed[id] = ownData({...pivot, definition: {...pivot.definition, filters}}); refreshIds.push(id);
    }
    if (!refreshIds.length && equalData(slicer, object.slicer)) return {status: "unchanged"};
    for (const id in document.pivotTables) if (Object.hasOwn(document.pivotTables, id)) budget.charge("maxMaterializedCells", 1);
    for (const id in document.sheetObjects) if (Object.hasOwn(document.sheetObjects, id)) budget.charge("maxMaterializedCells", 1);
    const candidate = ownData({...state, document: {...document, pivotTables: {...document.pivotTables, ...changed},
      sheetObjects: {...document.sheetObjects, [object.id]: {...object, slicer}}}});
    return refreshIds.length ? yield* planPivotDefinitionCalculation(base, candidate, refreshIds, registry, limits, now, budget) : {status: "prepared", state: candidate};
  } catch (error) {
    if (error instanceof CalculationLimitError) return {status: "rejected", code: "calculationLimit", message: error.message};
    if (error instanceof TypeError) return {status: "rejected", code: "invalidSlicerSelection", message: error.message};
    throw error;
  }
}
