import {readEnvironmentNumeric} from "./formula-environment";
import { runPivotCalculationPlan, type PivotCalculationPlan } from "./internal/pivot-calculation-plan";
import type { WorkbookCommand } from "./commands";
import type { AuthoredPivot, WorkbookState } from "./model/workbook";
import type { FormulaFunctionRegistryReadView } from "@msheet/formula-language";
import type { Preparation } from "./internal/command-coordinator";
import { ownData, type Immutable } from "./internal/owned-data";
import { equalData } from "./internal/equal-data";
import { CalculationLimitError, type CalculationBudget, type CalculationLimits } from "./model/calculation-limits";
import { decodeDocumentObjects } from "./decode-document-objects";
import { validateDocumentSlicerFilters } from "./features/document-slicer-filters";
import {planPivotDefinitionCalculation, type PivotDefinitionCalculationPreparation} from "./prepare-pivot-definition-calculation";

export function prepareSlicerConnections(...args: Parameters<typeof planSlicerConnections>): Preparation<WorkbookState> {
  return runPivotCalculationPlan(planSlicerConnections(...args));
}

export function* planSlicerConnections(base: Immutable<WorkbookState>, state: Immutable<WorkbookState>,
  command: Immutable<Extract<WorkbookCommand, {kind: "slicer.setConnections"}>>, registry: FormulaFunctionRegistryReadView,
  limits: CalculationLimits, now: Date, budget: CalculationBudget): PivotCalculationPlan<PivotDefinitionCalculationPreparation> {
  try {
    const {document} = state;
    if (typeof command.objectId !== "string" || !Object.hasOwn(document.sheetObjects, command.objectId)) throw new TypeError("Slicer does not exist.");
    const object = document.sheetObjects[command.objectId];
    if (object.kind !== "slicer") throw new TypeError("Object is not a slicer.");
    const denied = {status: "rejected", code: "worksheetProtected", message: "Worksheet protection prevents changing slicer connections."} as const;
    const protection = document.sheets[object.sheetId].protection;
    if (protection && !protection.permissions.editObjects) return denied;
    const decoded = decodeDocumentObjects({[object.id]: {...object, slicer: {...object.slicer, pivotTableIds: command.pivotIds}}}, {
      sheets: document.sheets, tables: document.tables, sources: document.pivotSources, pivots: document.pivotTables, names: document.namedRanges,
    }, budget)[object.id];
    if (decoded.kind !== "slicer") throw new TypeError("Expected slicer.");
    if (equalData(decoded, object)) return {status: "unchanged"};
    validateDocumentSlicerFilters(document.sheetObjects, document.pivotTables, budget, readEnvironmentNumeric(registry));
    budget.charge("maxMaterializedCells", object.slicer.pivotTableIds.length + decoded.slicer.pivotTableIds.length);
    const previous = new Set(object.slicer.pivotTableIds), next = new Set(decoded.slicer.pivotTableIds);
    // Retained filter values preserve selections whose source members retired.
    const first = document.pivotTables[object.slicer.pivotTableIds[0]];
    budget.charge("maxCellReads", first.definition.filters.length);
    const template = first.definition.filters.find(filter => filter.kind === "slicerItems" && filter.slicerId === object.id);
    const changed: Record<string, Immutable<AuthoredPivot>> = Object.create(null), refreshIds: string[] = [];
    for (const id of new Set([...previous, ...next])) {
      if (previous.has(id) === next.has(id) || !template) continue;
      const pivot = document.pivotTables[id], protection = document.sheets[pivot.sheetId].protection;
      if (protection && !protection.permissions.pivotTables) return denied;
      budget.charge("maxMaterializedCells", pivot.definition.filters.length + 1);
      const filters = pivot.definition.filters.filter(filter => filter.kind !== "slicerItems" || filter.slicerId !== object.id);
      if (next.has(id)) {
        if (filters.some(filter => filter.id === template.id)) throw new TypeError("Slicer filter identity conflicts with another filter.");
        filters.push(template);
      }
      changed[id] = ownData({...pivot, definition: {...pivot.definition, filters}}); refreshIds.push(id);
    }
    for (const id in document.pivotTables) if (Object.hasOwn(document.pivotTables, id)) budget.charge("maxMaterializedCells", 1);
    for (const id in document.sheetObjects) if (Object.hasOwn(document.sheetObjects, id)) budget.charge("maxMaterializedCells", 1);
    const candidate = ownData({...state, document: {...document, pivotTables: {...document.pivotTables, ...changed},
      sheetObjects: {...document.sheetObjects, [object.id]: decoded}}});
    return refreshIds.length ? yield* planPivotDefinitionCalculation(base, candidate, refreshIds, registry, limits, now, budget) : {status: "prepared", state: candidate};
  } catch (error) {
    if (error instanceof CalculationLimitError) return {status: "rejected", code: "calculationLimit", message: error.message};
    if (error instanceof TypeError) return {status: "rejected", code: "invalidSlicerConnections", message: error.message};
    throw error;
  }
}
