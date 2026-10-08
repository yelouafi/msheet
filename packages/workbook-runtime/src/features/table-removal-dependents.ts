import type { AuthoredTable, AuthoredPivot, PivotSource } from "../model/workbook";
import type { SheetObject } from "../model/chart";
import { ownData, type Immutable } from "../internal/owned-data";
import type { CalculationBudget } from "../model/calculation-limits";
import { prepareTableRemoval } from "./table-removal";
import { prepareChartTableColumnRemoval } from "./chart-table-columns";
import { prepareSheetObjectRemoval } from "./sheet-object-removal";
import { validatePivotFieldRemoval } from "./pivot-field-removal";

export interface TableOwnerRemoval {
  readonly table: Immutable<AuthoredTable>;
  readonly columns: readonly Immutable<AuthoredTable["columns"][number]>[];
  readonly entireTable: boolean;
}

/** Shared retirement policy for projected structural table/column deletions.
 * A surviving Pivot or slicer must retain every referenced source field. */
export function prepareTableRemovalDependents(input: {
  readonly tables: Readonly<Record<string, Immutable<AuthoredTable>>>;
  readonly pivots: Readonly<Record<string, Immutable<AuthoredPivot>>>;
  readonly sources: Readonly<Record<string, Immutable<PivotSource>>>;
  readonly objects: Readonly<Record<string, Immutable<SheetObject>>>;
}, removed: readonly TableOwnerRemoval[], budget: CalculationBudget) {
  let objects = input.objects, sources = input.sources;
  for (const removal of removed) {
    if (removal.entireTable) continue;
    budget.charge("maxMaterializedCells", removal.columns.length);
    const columnIds = new Set(removal.columns.map(column => column.id)), sourceIds = new Set<string>();
    for (const source of Object.values(input.sources)) {
      budget.charge("maxCellReads", 1);
      if (source.kind === "table" && source.tableId === removal.table.id) sourceIds.add(source.id);
    }
    for (const pivot of Object.values(input.pivots)) {
      budget.charge("maxCellReads", 1);
      if (sourceIds.has(pivot.sourceId)) validatePivotFieldRemoval(columnIds, pivot.definition, budget);
    }
    for (const object of Object.values(objects)) {
      budget.charge("maxCellReads", 1);
      if (object.kind === "slicer" && sourceIds.has(object.slicer.sourceId) && columnIds.has(object.slicer.fieldId))
        throw new TypeError("A slicer still uses a removed table column.");
    }
    objects = prepareChartTableColumnRemoval(objects, removal.table.id, columnIds, budget);
  }
  budget.charge("maxMaterializedCells", removed.length);
  const wholeTables = removed.filter(item => item.entireTable).map(item => item.table.id);
  let removedObjectIds: readonly string[] = [];
  if (wholeTables.length) {
    budget.charge("maxMaterializedCells", Object.keys(input.pivots).length + Object.keys(objects).length);
    const retirement = prepareTableRemoval({ids: wholeTables, tables: input.tables, sources: Object.values(input.sources),
      referencedSourceIds: [...Object.values(input.pivots).map(pivot => pivot.sourceId),
        ...Object.values(objects).flatMap(object => object.kind === "slicer" ? [object.slicer.sourceId] : [])]}, budget);
    if (retirement.status === "rejected") throw new TypeError(retirement.message);
    const retiredSources = new Set(retirement.sourceIds);
    budget.charge("maxMaterializedCells", Object.keys(input.sources).length + Object.keys(objects).length);
    sources = ownData(Object.fromEntries(Object.entries(input.sources).filter(([id]) => !retiredSources.has(id))));
    const retirementObjects = prepareSheetObjectRemoval({objects, removedTables: wholeTables, removedPivots: []});
    objects = retirementObjects.objects; removedObjectIds = retirementObjects.removedObjectIds;
  }
  return {sources, objects, removedObjectIds};
}
