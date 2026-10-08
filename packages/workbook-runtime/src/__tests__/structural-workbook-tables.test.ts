import { expect, it } from "vitest";
import { createEmptyWorkbook } from "../model/create-workbook";
import type { AuthoredCell, AuthoredTable } from "../model/workbook";
import { CellEditor, readStoredCell, storedCells } from "../internal/cell-store";
import { ownData } from "../internal/owned-data";
import { prepareStructuralWorkbookTables } from "../prepare-structural-workbook-tables";
import { decodeDocumentAuthored } from "../decode-document-authored";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
const budget = () => createCalculationBudget(resolveCalculationLimits());
function fixture() {
  const document = createEmptyWorkbook({rows: 30, cols: 10}).document, sheet = document.sheets["sheet-1"];
  const table: AuthoredTable = {id: "t", sheetId: sheet.id, name: "T", hasHeaders: true, range: {start: {row: 0, col: 1}, end: {row: 8, col: 2}},
    columns: [{id: "column-1", name: "C", index: 0, calculatedFormula: "=A6"}, {id: "column-2", name: "D", index: 1}]};
  const editor = new CellEditor<AuthoredCell>(null);
  for (const column of table.columns) editor.set(0, 1 + column.index, {content: {kind: "literal", input: column.name, value: column.name, source: {kind: "text"}}});
  for (let row = 1; row <= 8; row++) editor.set(row, 1, {content: {kind: "formula", formula: `=A${row + 5}`}});
  return ownData({...document, sheets: {...document.sheets, [sheet.id]: {...sheet, cells: editor.finish().cells}}, tables: {t: table}});
}
it("composes structural table insertion into exact net cell changes and reloadable ownership", () => {
  const source = fixture(), result = prepareStructuralWorkbookTables(source, "sheet-1", "col", "insert", 2, 1, 3, budget());
  expect(result.nextTableColumn).toBe(4);
  expect(result.document.tables.t.columns.map(column => column.id)).toEqual(["column-1", "column-3", "column-2"]);
  expect(readStoredCell(result.document.sheets["sheet-1"].cells, 0, 2)).toMatchObject({value: {content: {input: "Column2"}}});
  const replay = new CellEditor<AuthoredCell>(source.sheets["sheet-1"].cells);
  for (const change of result.changes["sheet-1"]) {
    expect(change.before).toEqual(readStoredCell(source.sheets["sheet-1"].cells, change.row, change.col));
    if (change.after.present) replay.set(change.row, change.col, change.after.value); else replay.delete(change.row, change.col);
  }
  expect([...storedCells(replay.finish().cells)]).toEqual([...storedCells(result.document.sheets["sheet-1"].cells)]);
  const encoded = {...result.document, sheets: Object.fromEntries(Object.entries(result.document.sheets).map(([id, sheet]) => [id,
    {...sheet, cells: [...storedCells(sheet.cells)].map(([row, col, data]) => ({row, col, data}))}]))};
  expect(decodeDocumentAuthored(encoded, budget()).document.tables).toEqual(result.document.tables);
});
it("retains transformed formulas as overrides through the composed row insertion", () => {
  const result = prepareStructuralWorkbookTables(fixture(), "sheet-1", "row", "insert", 5, 1, 3, budget());
  expect(result.document.tables.t.columns[0].calculatedFormulaOverrides).toEqual({6: true, 7: true, 8: true, 9: true});
  expect(readStoredCell(result.document.sheets["sheet-1"].cells, 6, 1)).toMatchObject({value: {content: {formula: "=A11"}}});
  expect(result.nextTableColumn).toBe(3);
});
it("returns retired owners for downstream settlement and rejects conflicting reservations", () => {
  const source = fixture();
  const removed = prepareStructuralWorkbookTables(source, "sheet-1", "col", "delete", 1, 2, 3, budget());
  expect(removed.document.tables).toEqual({});
  expect(removed.removed).toEqual([{table: source.tables.t, columns: source.tables.t.columns, entireTable: true}]);
  expect(() => prepareStructuralWorkbookTables(source, "sheet-1", "col", "insert", 2, 1, 2, budget())).toThrow("already exists");
  expect(source.tables.t.columns).toHaveLength(2);
});
it("allocates distinct identities and retains accumulated changes for multiple tables on one sheet", () => {
  const source = fixture(), editor = new CellEditor<AuthoredCell>(source.sheets["sheet-1"].cells);
  for (const [col, name] of [[1, "E"], [2, "F"]] as const) editor.set(12, col, {content: {kind: "literal", input: name, value: name, source: {kind: "text"}}});
  const second: AuthoredTable = {id: "u", sheetId: "sheet-1", name: "U", hasHeaders: true,
    range: {start: {row: 12, col: 1}, end: {row: 20, col: 2}}, columns: [{id: "column-3", name: "E", index: 0}, {id: "column-4", name: "F", index: 1}]};
  const input = ownData({...source, tables: {...source.tables, u: second}, sheets: {...source.sheets,
    "sheet-1": {...source.sheets["sheet-1"], cells: editor.finish().cells}}});
  const result = prepareStructuralWorkbookTables(input, "sheet-1", "col", "insert", 2, 1, 5, budget());
  expect(result.nextTableColumn).toBe(7);
  expect(result.document.tables.t.columns[1].id).toBe("column-5");
  expect(result.document.tables.u.columns[1].id).toBe("column-6");
  const replay = new CellEditor<AuthoredCell>(input.sheets["sheet-1"].cells);
  for (const change of result.changes["sheet-1"]) {
    if (change.after.present) replay.set(change.row, change.col, change.after.value); else replay.delete(change.row, change.col);
  }
  expect([...storedCells(replay.finish().cells)]).toEqual([...storedCells(result.document.sheets["sheet-1"].cells)]);
});
it("invalidates removed owners before movement without corrupting implicit references in a neighboring table", async () => {
  const {readStructuralFormulaBinding} = await import("../features/structural-formula-bindings");
  const source = fixture(), editor = new CellEditor<AuthoredCell>(source.sheets["sheet-1"].cells);
  editor.set(20, 8, {content: {kind: "formula", formula: "=SUM(T[C])"}});
  editor.set(1, 3, {content: {kind: "formula", formula: "=[@C]"}});
  const second: AuthoredTable = {id: "u", sheetId: "sheet-1", name: "U", hasHeaders: true,
    range: {start: {row: 0, col: 3}, end: {row: 8, col: 4}}, columns: [{id: "column-3", name: "C", index: 0}, {id: "column-4", name: "D", index: 1}]};
  const input = ownData({...source, tables: {...source.tables, u: second}, sheets: {...source.sheets,
    "sheet-1": {...source.sheets["sheet-1"], cells: editor.finish().cells, conditionalFormats: [{id: "r", priority: 0,
      ranges: [{start: {row: 1, col: 1}, end: {row: 1, col: 4}}], formulaAnchor: {row: 1, col: 1},
      condition: {type: "formula" as const, formula: "=[@C]>0"}, format: {bold: true}}]}}});
  const result = prepareStructuralWorkbookTables(input, "sheet-1", "col", "delete", 1, 2, 5, budget());
  const cells = result.document.sheets["sheet-1"].cells;
  expect(readStoredCell(cells, 20, 6)).toMatchObject({value: {content: {formula: "=SUM(#REF!)"}}});
  expect(readStoredCell(cells, 1, 1)).toMatchObject({value: {content: {formula: "=[@C]"}}});
  const bindings = result.document.sheets["sheet-1"].conditionalFormats![0].formulaBindings![0].bindings;
  const point = {row: 1, col: 1}, binding = bindings.find(binding => binding.range.start.col <= 1 && binding.range.end.col >= 1)!;
  expect(readStructuralFormulaBinding(binding, point, budget())).toBe("=[@C]>0");
  const replay = new CellEditor<AuthoredCell>(input.sheets["sheet-1"].cells);
  for (const change of result.changes["sheet-1"]) {
    if (change.after.present) replay.set(change.row, change.col, change.after.value); else replay.delete(change.row, change.col);
  }
  expect([...storedCells(replay.finish().cells)]).toEqual([...storedCells(cells)]);
});
it("retires chart selections and unused table sources while keeping chart presentation", () => {
  const source = fixture();
  const chart = {id: "chart", kind: "chart" as const, sheetId: "sheet-1", name: "Chart", zIndex: 0,
    anchor: {cell: {row: 15, col: 8}, offsetX: 0, offsetY: 0, width: 200, height: 100},
    chart: {title: "Keep", source: {kind: "table" as const, tableId: "t", orientation: "columns" as const, columnIds: ["column-2"]}}};
  const input = ownData({...source, sheetObjects: {chart}, pivotSources: {unused: {id: "unused", kind: "table" as const,
    tableId: "t", revision: 0, refreshPolicy: "manual" as const}}});
  const partial = prepareStructuralWorkbookTables(input, "sheet-1", "col", "delete", 2, 1, 3, budget());
  expect(partial.document.sheetObjects.chart.chart?.source).toBeUndefined();
  expect(partial.document.pivotSources.unused).toEqual(input.pivotSources.unused);
  const entire = prepareStructuralWorkbookTables(input, "sheet-1", "col", "delete", 1, 2, 3, budget());
  expect(entire.document.sheetObjects.chart.chart).toEqual({title: "Keep"});
  expect(entire.document.pivotSources).toEqual({});
  expect(input.sheetObjects.chart.chart.source.columnIds).toEqual(["column-2"]);
});
it("rejects table or field deletion used by a manual Pivot without changing authored input", async () => {
  const {normalizePivotDefinition} = await import("@msheet/pivot");
  const {storeDomainData} = await import("../model/domain-data");
  const source = fixture();
  const input = ownData({...source, pivotSources: {src: {id: "src", kind: "table" as const, tableId: "t", revision: 0, refreshPolicy: "manual" as const}},
    pivotTables: {p: {id: "p", name: "P", sheetId: "sheet-1", sourceId: "src", anchor: {row: 15, col: 6},
      definition: storeDomainData(normalizePivotDefinition({rowFieldIds: ["column-2"], columnFieldIds: [], filters: [], measures: []}))}}});
  expect(() => prepareStructuralWorkbookTables(input, "sheet-1", "col", "delete", 2, 1, 3, budget())).toThrow("still uses");
  expect(() => prepareStructuralWorkbookTables(input, "sheet-1", "col", "delete", 1, 2, 3, budget())).toThrow("still uses");
  expect(input.tables.t.columns).toEqual(source.tables.t.columns);
});
it("rematerializes totals after deleting all body rows and restores aggregates on insertion", () => {
  const source = fixture(), editor = new CellEditor<AuthoredCell>(source.sheets["sheet-1"].cells);
  editor.set(9, 1, {content: {kind: "formula", formula: "=SUBTOTAL(109,T[C])"}, format: {bold: true}});
  const input = ownData({...source, tables: {t: {...source.tables.t, showTotals: true,
    range: {start: {row: 0, col: 1}, end: {row: 9, col: 2}},
    columns: [{...source.tables.t.columns[0], total: {function: "sum" as const}}, source.tables.t.columns[1]]}},
    sheets: {...source.sheets, "sheet-1": {...source.sheets["sheet-1"], cells: editor.finish().cells}}});
  const empty = prepareStructuralWorkbookTables(input, "sheet-1", "row", "delete", 1, 8, 3, budget());
  expect(readStoredCell(empty.document.sheets["sheet-1"].cells, 1, 1)).toMatchObject({value: {content: {input: "Total"}, format: {bold: true}}});
  expect(empty.document.tables.t.columns[0].total).toEqual({function: "sum"});
  const grown = prepareStructuralWorkbookTables(empty.document, "sheet-1", "row", "insert", 1, 1, 3, budget());
  expect(readStoredCell(grown.document.sheets["sheet-1"].cells, 2, 1)).toMatchObject({value: {content: {formula: "=SUBTOTAL(109,T[C])"}, format: {bold: true}}});
  const replay = new CellEditor<AuthoredCell>(input.sheets["sheet-1"].cells);
  for (const change of empty.changes["sheet-1"]) {
    if (change.after.present) replay.set(change.row, change.col, change.after.value); else replay.delete(change.row, change.col);
  }
  expect([...storedCells(replay.finish().cells)]).toEqual([...storedCells(empty.document.sheets["sheet-1"].cells)]);
});
it("preserves authored totals through movement and does not recreate a deleted totals row", () => {
  const source = fixture(), editor = new CellEditor<AuthoredCell>(source.sheets["sheet-1"].cells);
  editor.set(9, 1, {content: {kind: "formula", formula: "=A10"}, format: {bold: true}});
  const input = ownData({...source, tables: {t: {...source.tables.t, showTotals: true,
    range: {start: {row: 0, col: 1}, end: {row: 9, col: 2}},
    columns: [{...source.tables.t.columns[0], totalOverride: {kind: "formula" as const, formula: "=A10"}}, source.tables.t.columns[1]]}},
    sheets: {...source.sheets, "sheet-1": {...source.sheets["sheet-1"], cells: editor.finish().cells}}});
  const moved = prepareStructuralWorkbookTables(input, "sheet-1", "row", "insert", 3, 2, 3, budget());
  expect(readStoredCell(moved.document.sheets["sheet-1"].cells, 11, 1)).toMatchObject({value: {content: {formula: "=A12"}, format: {bold: true}}});
  expect(moved.document.tables.t.columns[0].totalOverride).toEqual({kind: "formula", formula: "=A12"});
  const deleted = prepareStructuralWorkbookTables(input, "sheet-1", "row", "delete", 9, 1, 3, budget());
  expect(deleted.document.tables.t.showTotals).toBe(false);
  expect(readStoredCell(deleted.document.sheets["sheet-1"].cells, 8, 1)).toMatchObject({value: {content: {formula: "=A12"}}});
  expect(readStoredCell(deleted.document.sheets["sheet-1"].cells, 9, 1).present).toBe(false);
});
it("projects explicit region source fields through the root and rejects active field retirement", async () => {
  const {createPivotRegionSource, normalizePivotDefinition} = await import("@msheet/pivot");
  const {storeDomainData} = await import("../model/domain-data");
  const source = fixture();
  const region = createPivotRegionSource({id: "region", sheetId: "sheet-1", headerRow: 12,
    dataRange: {start: {row: 13, col: 5}, end: {row: 20, col: 7}},
    fields: [{id: "x", name: "X", sourceColumn: 5}, {id: "y", name: "Y", sourceColumn: 7}]}, {rows: 30, cols: 10});
  const input = ownData({...source, pivotSources: {region}});
  const moved = prepareStructuralWorkbookTables(input, "sheet-1", "col", "insert", 6, 1, 3, budget());
  expect(moved.document.pivotSources.region).toMatchObject({fields: [{id: "x", sourceColumn: 5}, {id: "y", sourceColumn: 8}]});
  const retired = prepareStructuralWorkbookTables(input, "sheet-1", "col", "delete", 5, 3, 3, budget());
  expect(retired.document.pivotSources).toEqual({});
  const active = ownData({...input, pivotTables: {p: {id: "p", name: "P", sheetId: "sheet-1", sourceId: "region", anchor: {row: 22, col: 0},
    definition: storeDomainData(normalizePivotDefinition({rowFieldIds: ["x"], columnFieldIds: [], measures: [], filters: []}))}}});
  const movedReport = prepareStructuralWorkbookTables(active, "sheet-1", "row", "insert", 10, 2, 3, budget());
  expect(movedReport.document.pivotTables.p.anchor).toEqual({row: 24, col: 0});
  expect(movedReport.document.pivotSources.region).toMatchObject({headerRow: 14, dataRange: {start: {row: 15}, end: {row: 22}}});
  expect(() => prepareStructuralWorkbookTables(active, "sheet-1", "col", "delete", 5, 1, 3, budget())).toThrow("still uses");
  expect(() => prepareStructuralWorkbookTables(active, "sheet-1", "col", "delete", 5, 3, 3, budget())).toThrow("still uses");
});
it("reserves fresh Pivot field identities across insertion, deletion and reinsertion", () => {
  const source = fixture();
  const input = ownData({...source, pivotSources: {range: {id: "range", kind: "range" as const, revision: 1, refreshPolicy: "manual" as const,
    sheetId: "sheet-1", range: {start: {row: 15, col: 5}, end: {row: 20, col: 7}}, fieldIds: ["a", "b", "c"]}}});
  const inserted = prepareStructuralWorkbookTables(input, "sheet-1", "col", "insert", 6, 1, 3, budget(), 10);
  expect(inserted.document.pivotSources.range).toMatchObject({fieldIds: ["a", "pivot-field-10", "b", "c"]});
  expect(inserted.nextPivotField).toBe(11);
  const deleted = prepareStructuralWorkbookTables(inserted.document, "sheet-1", "col", "delete", 6, 1, 3, budget(), inserted.nextPivotField);
  const again = prepareStructuralWorkbookTables(deleted.document, "sheet-1", "col", "insert", 6, 1, 3, budget(), deleted.nextPivotField);
  expect(again.document.pivotSources.range).toMatchObject({fieldIds: ["a", "pivot-field-11", "b", "c"]});
  expect(again.nextPivotField).toBe(12);
});

it("accepts table-scoped column identities when structurally editing multiple public tables", async () => {
  const { createWorkbookRuntime } = await import("../index");
  const runtime = createWorkbookRuntime({rows: 20, cols: 10}, () => {});
  for (const [name, row] of [["First", 0], ["Second", 4]] as const) {
    expect((await runtime.execute({kind: "table.create", sheetId: "sheet-1", name,
      start: {row, col: 0}, end: {row: row + 2, col: 1}})).status).toBe("committed");
  }
  const before = runtime.snapshot();
  expect(before.tables["table-1"].columns[0].id).toBe(before.tables["table-2"].columns[0].id);
  expect((await runtime.execute({kind: "sheet.spliceAxis", sheetId: "sheet-1", axis: "row", operation: "insert", index: 3, count: 1})).status).toBe("committed");
  expect(runtime.snapshot().tables["table-2"].range.start.row).toBe(5);
  expect((await runtime.execute({kind: "sheet.spliceAxis", sheetId: "sheet-1", axis: "column", operation: "insert", index: 1, count: 1})).status).toBe("committed");
  for (const table of Object.values(runtime.snapshot().tables)) {
    expect(table.columns).toHaveLength(3);
    expect(new Set(table.columns.map(column => column.id)).size).toBe(3);
  }
  expect(before.tables["table-2"].range.start.row).toBe(4);
});
