import type { GeneratedReferenceRegion } from "./model/generated-reference-region";
import { prepareStructuralPivotRange } from "./features/structural-pivot-range";
import { prepareStructuralPivotAnchors } from "./features/structural-pivot-anchors";
import { prepareStructuralPivotRegion } from "./features/structural-pivot-region";
import { prepareTableTotalCells } from "./features/table-totals";
import { prepareTableRemoval } from "./features/table-removal";
import { prepareChartTableColumnRemoval } from "./features/chart-table-columns";
import { prepareSheetObjectRemoval } from "./features/sheet-object-removal";
import { validatePivotFieldRemoval } from "./features/pivot-field-removal";
import { prepareStructuralTableReferences } from "./prepare-structural-table-references";
import { AxisSplice } from "./internal/axis-splice";
import { normalizeBounds } from "@msheet/core/bounds";
import type { AuthoredCell, AuthoredTable, AuthoredWorkbook } from "./model/workbook";
import { ownData, type Immutable } from "./internal/owned-data";
import { CellEditor, type CellChange } from "./internal/cell-store";
import { reconcileCellChanges } from "./internal/reconcile-cell-changes";
import type { CalculationBudget } from "./model/calculation-limits";
import { prepareStructuralWorkbookBase } from "./prepare-structural-workbook-base";
import { prepareStructuralTable } from "./features/structural-table";
import { prepareStructuralTableFormulas } from "./features/structural-table-formulas";
import { prepareStructuralTableCells } from "./features/structural-table-cells";
import { writeTableHeaderCells } from "./features/table-headers";

/** Private composition stage, not publishable yet. Removed table/column owners
 * are returned for reference and Pivot/chart settlement before calculation. */
export function prepareStructuralWorkbookTables(document: Immutable<AuthoredWorkbook>, sheetId: string,
  axis: "row" | "col", kind: "insert" | "delete", index: number, count: number,
  nextTableColumn: number, budget: CalculationBudget, nextPivotField = 1, generatedRegions?: readonly GeneratedReferenceRegion[]) {
  if (!Number.isSafeInteger(nextTableColumn) || nextTableColumn < 1) throw new TypeError("Invalid column identity counter.");
  const targetSheet = document.sheets[sheetId];
  if (!targetSheet) throw new TypeError("Missing structural target worksheet.");
  const splice = new AxisSplice(kind, axis === "row" ? targetSheet.gridRows : targetSheet.gridCols, index, count);
  const references = prepareStructuralTableReferences(document, sheetId, axis, splice, budget);
  const source = references.document;
  const base = prepareStructuralWorkbookBase(source, sheetId, axis, kind, index, count, budget, generatedRegions);
  const target = base.document.sheets[sheetId], sheets = {...base.document.sheets};
  const tables: Record<string, Immutable<AuthoredTable>> = Object.create(null);
  const changes: Record<string, readonly CellChange<AuthoredCell>[]> = {};
  for (const id of Object.keys(sheets)) {
    const final = reconcileCellChanges(document.sheets[id].cells, sheets[id].cells,
      [references.changes[id] ?? [], base.changes[id] ?? []], budget);
    if (final.changes.length) changes[id] = final.changes;
  }
  const removed: {table: Immutable<AuthoredTable>; columns: readonly Immutable<AuthoredTable["columns"][number]>[]; entireTable: boolean}[] = [];
  const used = new Set<string>();
  for (const table of Object.values(source.tables)) for (const column of table.columns) {
    budget.charge("maxCellReads", 1);
    if (used.has(column.id)) throw new TypeError("Duplicate table column identity.");
    used.add(column.id);
  }
  for (const table of Object.values(source.tables)) {
    budget.charge("maxMaterializedCells", 1);
    const host = sheets[table.sheetId];
    if (!host) throw new TypeError("Missing table worksheet.");
    const bounds = normalizeBounds(table.range);
    const additionCount = table.sheetId === sheetId && axis === "col" && kind === "insert"
      && index > bounds.topLeft.col && index <= bounds.bottomRight.col ? count : 0;
    if (!Number.isSafeInteger(nextTableColumn + additionCount)) throw new TypeError("Table column identity space exhausted.");
    budget.charge("maxMaterializedCells", additionCount);
    const additions = Array.from({length: additionCount}, () => {
      const id = `column-${nextTableColumn++}`;
      if (used.has(id)) throw new TypeError("Reserved table column identity already exists.");
      used.add(id); return {id};
    });
    const geometry = table.sheetId === sheetId ? prepareStructuralTable(table, axis, base.splice, additions, budget)
      : {table, removedColumns: [], addedColumns: []};
    if (geometry.removedColumns.length || !geometry.table)
      removed.push({table, columns: geometry.removedColumns, entireTable: !geometry.table});
    if (!geometry.table) continue;
    const formulas = prepareStructuralTableFormulas(table, geometry.table, host, target, axis, base.splice, budget, generatedRegions);
    const contents = prepareStructuralTableCells(formulas, host.cells, sheetId, axis, base.splice, budget);
    const headerEditor = new CellEditor<AuthoredCell>(contents.cells);
    if (geometry.addedColumns.length) writeTableHeaderCells(headerEditor, contents.table, budget);
    const headers = headerEditor.finish();
    const totals = prepareTableTotalCells(contents.table, headers.cells, budget);
    const final = reconcileCellChanges(document.sheets[host.id].cells, totals.cells,
      [changes[host.id] ?? [], contents.changes, headers.changes, totals.changes], budget);
    if (final.changes.length) changes[host.id] = final.changes; else delete changes[host.id];
    sheets[host.id] = ownData({...host, cells: final.cells});
    tables[table.id] = contents.table;
  }
  let sheetObjects = base.document.sheetObjects;
  for (const removal of removed) {
    if (removal.entireTable) continue;
    budget.charge("maxMaterializedCells", removal.columns.length);
    const columnIds = new Set(removal.columns.map(column => column.id)), sourceIds = new Set<string>();
    for (const source of Object.values(document.pivotSources)) {
      budget.charge("maxCellReads", 1);
      if (source.kind === "table" && source.tableId === removal.table.id) sourceIds.add(source.id);
    }
    for (const pivot of Object.values(document.pivotTables)) {
      budget.charge("maxCellReads", 1);
      if (sourceIds.has(pivot.sourceId)) validatePivotFieldRemoval(columnIds, pivot.definition, budget);
    }
    for (const object of Object.values(sheetObjects)) {
      budget.charge("maxCellReads", 1);
      if (object.kind === "slicer" && sourceIds.has(object.slicer.sourceId) && columnIds.has(object.slicer.fieldId))
        throw new TypeError("A slicer still uses a removed table column.");
    }
    sheetObjects = prepareChartTableColumnRemoval(sheetObjects, removal.table.id, columnIds, budget);
  }
  const wholeTables = removed.filter(item => item.entireTable).map(item => item.table.id);
  let pivotSources = document.pivotSources;
  let removedObjectIds = base.removedObjectIds;
  if (wholeTables.length) {
    budget.charge("maxMaterializedCells", Object.keys(document.pivotTables).length + Object.keys(sheetObjects).length);
    const retirement = prepareTableRemoval({ids: wholeTables, tables: document.tables, sources: Object.values(document.pivotSources),
      referencedSourceIds: [...Object.values(document.pivotTables).map(pivot => pivot.sourceId),
        ...Object.values(sheetObjects).flatMap(object => object.kind === "slicer" ? [object.slicer.sourceId] : [])]}, budget);
    if (retirement.status === "rejected") throw new TypeError(retirement.message);
    const retiredSources = new Set(retirement.sourceIds);
    budget.charge("maxMaterializedCells", Object.keys(document.pivotSources).length + Object.keys(sheetObjects).length);
    pivotSources = ownData(Object.fromEntries(Object.entries(document.pivotSources).filter(([id]) => !retiredSources.has(id))));
    const objects = prepareSheetObjectRemoval({objects: sheetObjects, removedTables: wholeTables, removedPivots: []});
    sheetObjects = objects.objects;
    removedObjectIds = ownData([...removedObjectIds, ...objects.removedObjectIds]);
  }
  if (!Number.isSafeInteger(nextPivotField) || nextPivotField < 1) throw new TypeError("Invalid Pivot field identity counter.");
  const fieldIds = new Set<string>();
  for (const source of Object.values(pivotSources)) {
    const ids = source.kind === "range" ? source.fieldIds : source.kind === "region" ? source.fields.map(field => field.id) : [];
    for (const id of ids) {budget.charge("maxCellReads", 1); fieldIds.add(id);}
  }
  const projectedSources = {...pivotSources};
  for (const source of Object.values(pivotSources)) {
    budget.charge("maxCellReads", 1);
    if (source.kind === "table" || source.sheetId !== sheetId) continue;
    const bounds = source.kind === "range" ? normalizeBounds(source.range) : undefined;
    const addedCount = bounds && axis === "col" && kind === "insert" && index > bounds.topLeft.col && index <= bounds.bottomRight.col ? count : 0;
    if (!Number.isSafeInteger(nextPivotField + addedCount)) throw new TypeError("Pivot field identity space exhausted.");
    budget.charge("maxMaterializedCells", addedCount);
    const additions = Array.from({length: addedCount}, () => {
      const id = `pivot-field-${nextPivotField++}`;
      if (fieldIds.has(id)) throw new TypeError("Reserved Pivot field identity already exists.");
      fieldIds.add(id); return id;
    });
    const projection = source.kind === "region" ? prepareStructuralPivotRegion(source, axis, splice, budget)
      : prepareStructuralPivotRange(source, axis, splice, additions, budget);
    const removedFields = new Set(projection.removedFieldIds);
    for (const pivot of Object.values(document.pivotTables)) {
      budget.charge("maxCellReads", 1);
      if (pivot.sourceId !== source.id) continue;
      if (!projection.source) throw new TypeError("A PivotTable still uses the removed Pivot source.");
      validatePivotFieldRemoval(removedFields, pivot.definition, budget);
    }
    for (const object of Object.values(sheetObjects)) {
      budget.charge("maxCellReads", 1);
      if (object.kind === "slicer" && object.slicer.sourceId === source.id
        && (!projection.source || removedFields.has(object.slicer.fieldId)))
        throw new TypeError("A slicer still uses a removed Pivot source field.");
    }
    if (projection.source) projectedSources[source.id] = projection.source; else delete projectedSources[source.id];
  }
  pivotSources = ownData(projectedSources);
  const pivotTables = prepareStructuralPivotAnchors(document.pivotTables, sheetId, axis, splice, budget);
  return {...base, document: ownData({...base.document, sheets, tables, sheetObjects, pivotSources, pivotTables}), changes: ownData(changes),
    nextTableColumn, nextPivotField, removed: ownData(removed), removedObjectIds};
}
