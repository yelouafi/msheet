import {clearManualRowsInBody, filterBody} from "./features/filter-snapshot-rows";
import {PackedCellCodec} from "./internal/packed-cell-codec";
import { prepareTableRemovalDependents } from "./features/table-removal-dependents";
import type { FormulaFunctionRegistryReadView } from "@msheet/formula-language";
import type { GeneratedReferenceRegion } from "./model/generated-reference-region";
import { prepareStructuralPivotRange } from "./features/structural-pivot-range";
import { prepareStructuralPivotAnchors } from "./features/structural-pivot-anchors";
import { prepareStructuralPivotRegion } from "./features/structural-pivot-region";
import { prepareTableTotalCells } from "./features/table-totals";
import { validatePivotFieldRemoval } from "./features/pivot-field-removal";
import { prepareStructuralTableReferences } from "./prepare-structural-table-references";
import { AxisSplice } from "./internal/axis-splice";
import { normalizeBounds } from "@msheet/core/bounds";
import type { AuthoredCell, AuthoredTable, AuthoredWorkbook } from "./model/workbook";
import { ownData, type Immutable } from "./internal/owned-data";
import { CellEditor, type CellChange } from "./internal/cell-store";
import { reconcileCellChanges } from "./internal/reconcile-cell-changes";
import type { CalculationBudget } from "./model/calculation-limits";
import { planStructuralWorkbookBase } from "./prepare-structural-workbook-base";
import { prepareStructuralTable } from "./features/structural-table";
import { prepareStructuralTableFormulas } from "./features/structural-table-formulas";
import { prepareStructuralTableCells } from "./features/structural-table-cells";
import { writeTableHeaderCells } from "./features/table-headers";

/** Private composition stage, not publishable yet. Removed table/column owners
 * are returned for reference and Pivot/chart settlement before calculation. */
export function* planStructuralWorkbookTables(document: Immutable<AuthoredWorkbook>, sheetId: string,
  axis: "row" | "col", kind: "insert" | "delete", index: number, count: number,
  nextTableColumn: number, budget: CalculationBudget, nextPivotField = 1, generatedRegions?: readonly GeneratedReferenceRegion[], expandTableId?: string,
  registry?: FormulaFunctionRegistryReadView) {
  if (!Number.isSafeInteger(nextTableColumn) || nextTableColumn < 1) throw new TypeError("Invalid column identity counter.");
  const targetSheet = document.sheets[sheetId];
  if (!targetSheet) throw new TypeError("Missing structural target worksheet.");
  const splice = new AxisSplice(kind, axis === "row" ? targetSheet.gridRows : targetSheet.gridCols, index, count);
  if (expandTableId) {
    const expanded = document.tables[expandTableId];
    if (!expanded || expanded.sheetId !== sheetId || kind !== "insert") throw new TypeError("Invalid table insertion owner.");
    if (count > splice.nextSize - 1 - normalizeBounds(expanded.range).bottomRight[axis])
      throw new TypeError("Table insertion exceeds the worksheet axis.");
  }
  const references = prepareStructuralTableReferences(document, sheetId, axis, splice, budget, registry);
  let source = references.document;
  const projections = new Map<string, ReturnType<typeof prepareStructuralTable>>();
  const used = new Set<string>();
  for (const table of Object.values(source.tables)) {
    const local = new Set<string>();
    for (const column of table.columns) {
      budget.charge("maxCellReads", 1);
      // Column identities are scoped to their table. Keep a workbook-wide set
      // only to prevent newly reserved identities from colliding with imports.
      if (local.has(column.id)) throw new TypeError("Duplicate table column identity.");
      local.add(column.id);
      used.add(column.id);
    }
  }
  for (const table of Object.values(source.tables)) {
    budget.charge("maxMaterializedCells", 1);
    const host = source.sheets[table.sheetId];
    if (!host) throw new TypeError("Missing table worksheet.");
    const bounds = normalizeBounds(table.range);
    const additionCount = table.sheetId === sheetId && axis === "col" && kind === "insert"
      && (table.id === expandTableId || index > bounds.topLeft.col && index <= bounds.bottomRight.col
        && index < splice.size - count) ? count : 0;
    if (!Number.isSafeInteger(nextTableColumn + additionCount)) throw new TypeError("Table column identity space exhausted.");
    budget.charge("maxMaterializedCells", additionCount);
    const additions = Array.from({length: additionCount}, () => {
      const id = `column-${nextTableColumn++}`;
      if (used.has(id)) throw new TypeError("Reserved table column identity already exists.");
      used.add(id); return {id};
    });
    const droppedBodies: {top: number; bottom: number}[] = [];
    const geometry = table.sheetId === sheetId ? prepareStructuralTable(table, axis, splice, additions, budget, table.id === expandTableId, droppedBodies)
      : {table, removedColumns: [], addedColumns: []};
    projections.set(table.id, geometry);
    if (!geometry.table && table.filter) droppedBodies.push(filterBody(table));
    let cleared = host;
    for (const body of droppedBodies) {
      cleared = clearManualRowsInBody(cleared, body, budget);
    }
    if (cleared !== host) source = ownData({...source, sheets: {...source.sheets, [host.id]: cleared}});
  }
  // Clear dropped owners' manual flags in their old bodies, before row metadata
  // is projected, just like dropped worksheet filter criteria.
  const base = yield* planStructuralWorkbookBase(source, sheetId, axis, kind, index, count, budget, generatedRegions, registry);
  const target = base.document.sheets[sheetId], sheets = {...base.document.sheets};
  const tables: Record<string, Immutable<AuthoredTable>> = Object.create(null);
  const changes: Record<string, readonly CellChange<AuthoredCell>[]> = {};
  for (const id of Object.keys(sheets)) {
    const final = reconcileCellChanges(document.sheets[id].cells, sheets[id].cells,
      [references.changes[id] ?? [], base.changes[id] ?? []], budget);
    if (final.changes.length) changes[id] = final.changes;
  }
  const removed: {table: Immutable<AuthoredTable>; columns: readonly Immutable<AuthoredTable["columns"][number]>[]; entireTable: boolean}[] = [];
  for (const table of Object.values(source.tables)) {
    const host = sheets[table.sheetId], geometry = projections.get(table.id)!;
    if (geometry.removedColumns.length || !geometry.table)
      removed.push({table, columns: geometry.removedColumns, entireTable: !geometry.table});
    if (!geometry.table) continue;
    const formulas = prepareStructuralTableFormulas(table, geometry.table, host, target, axis, base.splice, budget, generatedRegions);
    const contents = prepareStructuralTableCells(formulas, host.cells, sheetId, axis, base.splice, budget);
    const headerEditor = new CellEditor<AuthoredCell>(contents.cells, new PackedCellCodec<AuthoredCell>());
    if (geometry.addedColumns.length) writeTableHeaderCells(headerEditor, contents.table, budget, host);
    const headers = headerEditor.finish();
    const totals = prepareTableTotalCells(contents.table, headers.cells, budget);
    const final = reconcileCellChanges(document.sheets[host.id].cells, totals.cells,
      [changes[host.id] ?? [], contents.changes, headers.changes, totals.changes], budget);
    if (final.changes.length) changes[host.id] = final.changes; else delete changes[host.id];
    sheets[host.id] = ownData({...sheets[host.id], cells: final.cells});
    tables[table.id] = contents.table;
  }
  const dependents = prepareTableRemovalDependents({tables: document.tables, sources: document.pivotSources,
    pivots: document.pivotTables, objects: base.document.sheetObjects}, removed, budget);
  const sheetObjects = dependents.objects;
  let pivotSources = dependents.sources;
  const removedObjectIds = ownData([...base.removedObjectIds, ...dependents.removedObjectIds]);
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
    const addedCount = bounds && axis === "col" && kind === "insert" && index > bounds.topLeft.col && index <= bounds.bottomRight.col && index < splice.size - count ? count : 0;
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

export function prepareStructuralWorkbookTables(...args: Parameters<typeof planStructuralWorkbookTables>) {
  const plan = planStructuralWorkbookTables(...args);
  let step = plan.next();
  while (!step.done) step = plan.next();
  return step.value;
}
