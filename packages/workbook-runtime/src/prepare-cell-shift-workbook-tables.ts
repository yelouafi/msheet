import {clearManualRowsInBody} from "./features/filter-snapshot-rows";
import {PackedCellCodec} from "./internal/packed-cell-codec";
import type { AuthoredWorkbook, AuthoredTable, AuthoredCell } from "./model/workbook";
import type {FormulaFunctionRegistryReadView} from "@msheet/formula-language";
import type { CellShift } from "./internal/cell-shift";
import { CellEditor, type CellChange } from "./internal/cell-store";
import { ownData, type Immutable } from "./internal/owned-data";
import { reconcileCellChanges } from "./internal/reconcile-cell-changes";
import type { CalculationBudget } from "./model/calculation-limits";
import { prepareCellShiftTableOwners } from "./prepare-cell-shift-table-owners";
import { prepareCellShiftTableReferences } from "./prepare-cell-shift-table-references";
import { prepareCellShiftWorkbookCells } from "./prepare-cell-shift-workbook-cells";
import { prepareCellShiftTableFormulas } from "./features/cell-shift-table-formulas";
import { prepareCellShiftTableCells } from "./features/cell-shift-table-cells";
import { writeTableHeaderCells } from "./features/table-headers";
import { prepareTableTotalCells } from "./features/table-totals";
import { prepareTableRemovalDependents } from "./features/table-removal-dependents";

/** Private table composition, not a complete cell-shift candidate. Other
 * reference owners, generated regions and calculation still require settlement. */
export function prepareCellShiftWorkbookTables(document: Immutable<AuthoredWorkbook>, sheetId: string,
  shift: CellShift, nextTableColumn: number, budget: CalculationBudget, registry?: FormulaFunctionRegistryReadView) {
  const geometry = prepareCellShiftTableOwners(document.tables, sheetId, shift, nextTableColumn, budget);
  const references = prepareCellShiftTableReferences(document, geometry.removed, budget, registry,
    (id, cell) => id !== sheetId || shift.mapCoordinate(cell) !== null);
  const cells = prepareCellShiftWorkbookCells(references.document, sheetId, shift, budget);
  const sheets = {...cells.document.sheets};
  for (const body of geometry.droppedBodies) sheets[sheetId] = clearManualRowsInBody(sheets[sheetId], body, budget);
  const target = sheets[sheetId];
  const tables: Record<string, Immutable<AuthoredTable>> = Object.create(null);
  const changes: Record<string, readonly CellChange<AuthoredCell>[]> = Object.create(null);
  for (const [id, sheet] of Object.entries(sheets)) {
    const final = reconcileCellChanges(document.sheets[id].cells, sheet.cells, [references.changes[id] ?? [], cells.changes[id] ?? []], budget);
    if (final.changes.length) changes[id] = final.changes;
  }
  for (const [id, projected] of Object.entries(geometry.tables)) {
    budget.charge("maxCellReads", 1);
    const previous = references.document.tables[id], host = sheets[projected.sheetId];
    if (!previous || !host) throw new TypeError("Missing cell shift table owner.");
    const formulas = prepareCellShiftTableFormulas(previous, projected, host, target, shift, budget);
    const contents = prepareCellShiftTableCells(previous, formulas, host.cells, sheetId, shift, budget);
    const headerEditor = new CellEditor<AuthoredCell>(contents.cells, new PackedCellCodec<AuthoredCell>());
    if (geometry.projections[id]?.addedColumns.length) writeTableHeaderCells(headerEditor, contents.table, budget, host);
    const headers = headerEditor.finish();
    const totals = prepareTableTotalCells(contents.table, headers.cells, budget);
    const final = reconcileCellChanges(document.sheets[host.id].cells, totals.cells,
      [changes[host.id] ?? [], contents.changes, headers.changes, totals.changes], budget);
    if (final.changes.length) changes[host.id] = final.changes; else delete changes[host.id];
    sheets[host.id] = ownData({...host, cells: final.cells}); tables[id] = contents.table;
  }
  const dependents = prepareTableRemovalDependents({tables: document.tables, sources: document.pivotSources,
    pivots: document.pivotTables, objects: cells.document.sheetObjects}, geometry.removed, budget);
  return {document: ownData({...cells.document, sheets, tables, pivotSources: dependents.sources, sheetObjects: dependents.objects}),
    changes: ownData(changes), nextTableColumn: geometry.nextTableColumn, removed: geometry.removed, removedObjectIds: dependents.removedObjectIds};
}
