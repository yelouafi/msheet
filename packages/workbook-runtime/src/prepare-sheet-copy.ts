import {withAutomaticRows} from "./automatic-row-heights";
import {prepareCopyRangeComments} from "./features/copy-range-comments";
import type { FormulaFunctionRegistryReadView } from "@msheet/formula-language";
import { copyAuthoredSheet } from "./features/sheet-copy-sheet";
import { copySheetTable } from "./features/sheet-copy-table";
import { ownData, type Immutable } from "./internal/owned-data";
import { storedCells, type CellChange } from "./internal/cell-store";
import type { CalculationBudget, CalculationLimits } from "./model/calculation-limits";
import type { AuthoredCell, AuthoredTable, CalculatedPivot, WorkbookState } from "./model/workbook";
import type { Preparation } from "./internal/command-coordinator";
import { runPivotCalculationPlan, type PivotCalculationPlan } from "./internal/pivot-calculation-plan";
import { prepareWorkbookSheetCopyOwners } from "./prepare-sheet-copy-owners";
import { prepareWorkbookSheetCopyNames } from "./prepare-sheet-copy-names";
import { planWorkbookSheetCopyPivots } from "./prepare-sheet-copy-pivots";
import { prepareWorkbookSheetCopyObjects } from "./prepare-sheet-copy-objects";
import {planCalculatedState} from "./prepare-calculated-state";
import { copySheetExternalSlicerConnections } from "./features/sheet-copy-external-slicers";
import { planSheetCopyExternalReports } from "./prepare-sheet-copy-external-reports";

type SheetCopyPreparation = Preparation<WorkbookState> & {readonly retainedPivots?: Readonly<Record<string, Immutable<CalculatedPivot>>>};

/** Assemble and calculate independent copy owners, reconciling cross-sheet
 * controls against retained Pivot inputs. Command settling and publication
 * remain separate root responsibilities. */
export function prepareSheetCopy(...args: Parameters<typeof planSheetCopy>): SheetCopyPreparation {
  return runPivotCalculationPlan(planSheetCopy(...args));
}

export function* planSheetCopy(state: Immutable<WorkbookState>, sheetId: string, beforeSheetId: string | null,
  registry: FormulaFunctionRegistryReadView, limits: CalculationLimits, now: Date, budget: CalculationBudget): PivotCalculationPlan<SheetCopyPreparation> {
  if (beforeSheetId !== null && !Object.hasOwn(state.document.sheets, beforeSheetId)) throw new TypeError("Missing sheet copy destination.");
  const plan = prepareWorkbookSheetCopyOwners(state, sheetId, budget);
  const source = state.document.sheets[sheetId]!;
  function* residentThreads() {
    for (const id of state.document.sheetOrder) {
      budget.charge("maxCellReads", 1);
      for (const [, , cell] of storedCells<AuthoredCell>(state.document.sheets[id].cells)) {
        budget.charge("maxCellReads", 1);
        if (cell.commentThread) yield cell.commentThread;
      }
    }
  }
  const cells = prepareCopyRangeComments(source.cells, {topLeft: {row: 0, col: 0},
    bottomRight: {row: source.gridRows - 1, col: source.gridCols - 1}}, residentThreads(), budget);
  const sheet = copyAuthoredSheet({...source, cells}, plan.bindings, plan.mapping, budget);
  const pivots = yield* planWorkbookSheetCopyPivots(state, plan, budget);
  const objects = prepareWorkbookSheetCopyObjects(state, plan, pivots, budget);
  const externalReports = yield* planSheetCopyExternalReports(state, plan.mapping.objects, objects, budget);
  if (externalReports.status === "rejected") return externalReports;
  const retainedPivots = ownData({...pivots.calculations, ...externalReports.calculations});
  const externalSlicers = copySheetExternalSlicerConnections(state.document.sheetObjects, plan.mapping, pivots.reports, budget);
  for (const object of Object.values(externalSlicers)) {
    budget.charge("maxCellReads", 1);
    const protection = state.document.sheets[object.sheetId]!.protection;
    if (protection && !protection.permissions.editObjects)
      return {status: "rejected" as const, code: "worksheetProtected", message: "Worksheet protection prevents changing an external slicer connection."};
  }
  const names = prepareWorkbookSheetCopyNames(state, plan, budget);
  const tables: Record<string, Immutable<AuthoredTable>> = Object.create(null);
  for (const [oldId, id] of Object.entries(plan.mapping.tables)) {
    budget.charge("maxMaterializedCells", 1);
    const table = state.document.tables[oldId];
    if (!table) throw new TypeError("Missing copied table owner.");
    tables[id] = copySheetTable(table, {id, name: plan.names.tables[oldId]!, columnIds: plan.mapping.columns}, plan.bindings, budget);
  }
  budget.charge("maxMaterializedCells", state.document.sheetOrder.length + 1);
  const sheetOrder = [...state.document.sheetOrder];
  sheetOrder.splice(beforeSheetId === null ? sheetOrder.length : sheetOrder.indexOf(beforeSheetId), 0, sheet.id);
  let candidate = ownData({...state, identities: plan.identities, document: {...state.document,
    sheets: {...state.document.sheets, [sheet.id]: sheet}, sheetOrder, namedRanges: names,
    tables: {...state.document.tables, ...tables}, pivotTables: {...state.document.pivotTables, ...externalReports.reports, ...pivots.reports},
    pivotSources: {...state.document.pivotSources, ...pivots.sources}, sheetObjects: {...state.document.sheetObjects, ...externalSlicers, ...objects},
  }, calculation: {...state.calculation, pivots: {...state.calculation.pivots, ...retainedPivots},
    programs: {...state.calculation.programs, [sheet.id]: null}, filteredRows: {...state.calculation.filteredRows, [sheet.id]: {}},
  }});
  const copiedRows = [];
  for (const row of state.automaticRows ?? []) {
    budget.charge("maxMaterializedCells", 1);
    if (row.sheetId === sheetId) copiedRows.push({...row, sheetId: sheet.id});
  }
  if (copiedRows.length) candidate = withAutomaticRows(candidate, [...state.automaticRows!, ...copiedRows]);
  const changes: CellChange<AuthoredCell>[] = [];
  for (const [row, col, value] of storedCells<AuthoredCell>(sheet.cells)) {
    budget.charge("maxCellReads", 1);
    budget.charge("maxMaterializedCells", 1);
    changes.push({row, col, before: {present: false}, after: {present: true, value}});
  }
  const result = (yield* planCalculatedState(candidate, {[sheet.id]: changes}, registry, limits, now, budget, false,
    // The copy shows the winners the source shows.
    {claims: {...state.calculation.spillAnchors, [sheet.id]: state.calculation.spillAnchors[sheetId] ?? null}}));
  return result.status === "prepared" ? {...result, retainedPivots} : result;
}
