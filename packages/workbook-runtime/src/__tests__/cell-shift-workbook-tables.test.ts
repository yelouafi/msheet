import { expect, it } from "vitest";
import { FORMULA_FUNCTION_PACK as aggregates } from "@msheet/formula-pack-aggregates";
import { WorkbookRuntime } from "../WorkbookRuntime";
import { loadWorkbookRuntime } from "../index";
import { CellShift } from "../internal/cell-shift";
import { CellEditor, readStoredCell, storedCells } from "../internal/cell-store";
import type { AuthoredCell } from "../model/workbook";
import { ownData } from "../internal/owned-data";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
import { prepareCellShiftWorkbookTables } from "../prepare-cell-shift-workbook-tables";
import { prepareCellShiftTableOwners } from "../prepare-cell-shift-table-owners";
import { prepareCalculatedState } from "../prepare-calculated-state";
import { prepareWorkbookCandidate } from "../prepare-workbook-candidate";
import { createFormulaEnvironment } from "../formula-environment";
import { exportWorkbookDocument } from "../export-workbook-document";
const limits = resolveCalculationLimits(), registry = createFormulaEnvironment([aggregates]);
const budget = (overrides = {}) => createCalculationBudget(resolveCalculationLimits(overrides));

async function fixture() {
  const runtime = new WorkbookRuntime({rows: 30, cols: 10, formulaFunctionPacks: [aggregates]}, () => {});
  await runtime.execute({kind: "sheet.create", name: "Other"});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
    {row: 0, col: 1, input: "Amount"}, {row: 0, col: 2, input: "Double"},
    {row: 1, col: 1, input: "2"}, {row: 2, col: 1, input: "3"}, {row: 3, col: 1, input: "4"}]});
  expect((await runtime.execute({kind: "table.create", sheetId: "sheet-1", start: {row: 0, col: 1}, end: {row: 3, col: 2}, name: "Sales", hasHeaders: true})).status).toBe("committed");
  const table = runtime.read().state.document.tables["table-1"];
  expect((await runtime.execute({kind: "table.setColumnFormula", tableId: table.id, columnId: table.columns[1].id,
    formula: "=[@Amount]*2", overridePolicy: "replace"})).status).toBe("committed");
  await runtime.execute({kind: "cells.write", sheetId: "sheet-2", writes: [{row: 0, col: 0, input: "=SUM(Sales[Double])"}, {row: 1, col: 0, input: "=Sheet1!B2"}]});
  return runtime;
}

function prepare(runtime: WorkbookRuntime, shift: CellShift) {
  const before = runtime.read().state;
  const authored = prepareCellShiftWorkbookTables(before.document, "sheet-1", shift, before.identities.nextTableColumn, budget());
  const calculated = prepareCalculatedState(ownData({...before, document: authored.document,
    identities: {...before.identities, nextTableColumn: authored.nextTableColumn}}), authored.changes, registry, limits, new Date(0), budget());
  if (calculated.status !== "prepared") throw new Error(JSON.stringify(calculated));
  const candidate = prepareWorkbookCandidate(before, ownData(calculated.state), registry, limits, new Date(0), budget());
  if (candidate.status !== "prepared") throw new Error(JSON.stringify(candidate));
  const loaded = loadWorkbookRuntime(exportWorkbookDocument(ownData(candidate.state), budget()), {formulaFunctionPacks: [aggregates]}, () => {});
  if (loaded.status !== "loaded") throw new Error(JSON.stringify(loaded));
  return {authored, runtime: loaded.runtime};
}

it("settles inserted table columns into reloadable calculated data with exact net changes", async () => {
  const runtime = await fixture(), before = runtime.read(), oldTable = before.state.document.tables["table-1"];
  let publications = 0; runtime.subscribe(() => publications++);
  const result = prepare(runtime, new CellShift("insert", "col", 10, 2, 1, 0, 3));
  const table = result.authored.document.tables[oldTable.id];
  expect(table.columns.map(column => column.id)).toEqual([oldTable.columns[0].id, `column-${before.state.identities.nextTableColumn}`, oldTable.columns[1].id]);
  expect(table.range).toEqual({start: {row: 0, col: 1}, end: {row: 3, col: 3}});
  expect(result.authored.document.sheets["sheet-1"].gridCols).toBe(10);
  expect(result.runtime.snapshot().cell("sheet-1", {row: 1, col: 3})?.value).toEqual({kind: "number", value: 4});
  expect(result.runtime.snapshot().cell("sheet-2", {row: 0, col: 0})?.value).toEqual({kind: "number", value: 18});
  expect((await result.runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 1, input: "5"}]})).status).toBe("committed");
  expect(result.runtime.snapshot().cell("sheet-2", {row: 0, col: 0})?.value).toEqual({kind: "number", value: 24});
  for (const [id, changes] of Object.entries(result.authored.changes)) {
    const editor = new CellEditor<AuthoredCell>(before.state.document.sheets[id].cells), keys = new Set<string>();
    for (const change of changes) {
      expect(change.before).toEqual(readStoredCell(before.state.document.sheets[id].cells, change.row, change.col));
      expect(keys.has(`${change.row}/${change.col}`)).toBe(false); keys.add(`${change.row}/${change.col}`);
      if (change.after.present) editor.set(change.row, change.col, change.after.value); else editor.delete(change.row, change.col);
    }
    expect([...storedCells(editor.finish().cells)]).toEqual([...storedCells(result.authored.document.sheets[id].cells)]);
  }
  expect(runtime.read()).toBe(before); expect(publications).toBe(0);
});

it("invalidates deleted column references before movement and preserves the error through later geometry edits", async () => {
  const runtime = await fixture(), before = runtime.read().state;
  const result = prepare(runtime, new CellShift("delete", "col", 10, 1, 1, 0, 3));
  const table = result.authored.document.tables["table-1"];
  expect(table.columns.map(column => column.id)).toEqual([before.document.tables["table-1"].columns[1].id]);
  expect(table.columns[0].calculatedFormula).toBe("=#REF!*2");
  expect(result.runtime.snapshot().cell("sheet-2", {row: 0, col: 0})?.value).toMatchObject({kind: "error", type: "#REF!"});
  expect(result.runtime.snapshot().cell("sheet-2", {row: 1, col: 0})?.value).toMatchObject({kind: "error", type: "#REF!"});
  const next = prepareCellShiftTableOwners(result.authored.document.tables, "sheet-1", new CellShift("insert", "row", 30, 2, 1, 1, 1),
    result.authored.nextTableColumn, budget());
  expect(next.tables[table.id].columns[0].id).toBe(table.columns[0].id);
  expect(next.tables[table.id].columns[0].calculatedFormula).toBe("=#REF!*2");
});

it("deletes a complete table lane and invalidates explicit references without moving an outside table", async () => {
  const runtime = await fixture();
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
    {row: 12, col: 1, input: "Amount"}, {row: 12, col: 2, input: "Double"}, {row: 13, col: 1, input: "9"}]});
  await runtime.execute({kind: "table.create", sheetId: "sheet-1", start: {row: 12, col: 1}, end: {row: 15, col: 2}, name: "Outside"});
  const outside = runtime.read().state.document.tables["table-2"];
  await runtime.execute({kind: "table.setColumnFormula", tableId: outside.id, columnId: outside.columns[1].id, formula: "=[@Amount]*2", overridePolicy: "replace"});
  const result = prepare(runtime, new CellShift("delete", "col", 10, 0, 10, 0, 3));
  expect(result.authored.document.tables["table-1"]).toBeUndefined();
  expect(result.authored.document.tables[outside.id].range).toEqual(outside.range);
  expect(result.runtime.snapshot().cell("sheet-1", {row: 13, col: 2})?.value).toEqual({kind: "number", value: 18});
  expect(readStoredCell(result.authored.document.sheets["sheet-2"].cells, 0, 0)).toMatchObject({value: {content: {formula: "=SUM(#REF!)"}}});
});

it("updates hyperlinks on foreign sheets and preserves unrelated formulas and targets", async () => {
  const runtime = await fixture(), state = runtime.read().state, editor = new CellEditor<AuthoredCell>(state.document.sheets["sheet-2"].cells);
  editor.set(3, 0, {content: {kind: "literal", input: "Go", value: "Go"}, hyperlink: {kind: "range", sheetId: "sheet-1",
    areas: [{start: {row: 1, col: 1}, end: {row: 1, col: 1}}, {start: {row: 2, col: 2}, end: {row: 2, col: 2}}]}});
  editor.set(4, 0, {content: {kind: "formula", formula: "=B2"}, hyperlink: {kind: "range", sheetId: "sheet-2", range: {start: {row: 1, col: 1}, end: {row: 1, col: 1}}}});
  const document = ownData({...state.document, sheets: {...state.document.sheets,
    "sheet-2": {...state.document.sheets["sheet-2"], cells: editor.finish().cells}}});
  const result = prepareCellShiftWorkbookTables(document, "sheet-1", new CellShift("delete", "col", 10, 1, 1, 0, 3), state.identities.nextTableColumn, budget());
  expect(readStoredCell(result.document.sheets["sheet-2"].cells, 3, 0)).toMatchObject({value: {hyperlink: {areas: [{start: {row: 2, col: 1}, end: {row: 2, col: 1}}]}}});
  expect(readStoredCell(result.document.sheets["sheet-2"].cells, 4, 0)).toEqual(readStoredCell(document.sheets["sheet-2"].cells, 4, 0));
});

it("retires chart column selections and unused table sources but rejects fields used by a Pivot", async () => {
  const runtime = await fixture(), state = runtime.read().state, table = state.document.tables["table-1"];
  const chart = {id: "chart", kind: "chart" as const, sheetId: "sheet-2", name: "Chart", zIndex: 0,
    anchor: {cell: {row: 15, col: 5}, offsetX: 0, offsetY: 0, width: 200, height: 100},
    chart: {title: "Keep", source: {kind: "table" as const, tableId: table.id, orientation: "columns" as const, columnIds: [table.columns[1].id]}}};
  const document = ownData({...state.document, sheetObjects: {chart}, pivotSources: {unused: {id: "unused", kind: "table" as const,
    tableId: table.id, revision: 0, refreshPolicy: "manual" as const}}});
  const partial = prepareCellShiftWorkbookTables(document, "sheet-1", new CellShift("delete", "col", 10, 2, 1, 0, 3), state.identities.nextTableColumn, budget());
  expect(partial.document.sheetObjects.chart.chart?.source).toBeUndefined();
  const entire = prepareCellShiftWorkbookTables(document, "sheet-1", new CellShift("delete", "col", 10, 0, 10, 0, 3), state.identities.nextTableColumn, budget());
  expect(entire.document.sheetObjects.chart.chart).toEqual({title: "Keep"}); expect(entire.document.pivotSources).toEqual({});
  expect((await runtime.execute({kind: "pivot.create", name: "P", sheetId: "sheet-2", anchor: {row: 5, col: 5}, source: {kind: "table", tableId: table.id, refreshPolicy: "manual"},
    definition: {rowFieldIds: [table.columns[0].id], columnFieldIds: [], filters: [], measures: []}})).status).toBe("committed");
  const captured = runtime.read();
  for (const count of [1, 2]) expect(() => prepareCellShiftWorkbookTables(captured.state.document, "sheet-1",
    new CellShift("delete", "col", 10, 1, count, 0, 3), captured.state.identities.nextTableColumn, budget())).toThrow("still uses");
  expect(runtime.read()).toBe(captured);
});

it("leaves the authoritative runtime and identity counter unchanged after late preparation failure", async () => {
  const runtime = await fixture(), before = runtime.read();
  expect(() => prepareCellShiftWorkbookTables(before.state.document, "sheet-1", new CellShift("insert", "col", 10, 2, 1, 0, 3),
    before.state.identities.nextTableColumn, budget({maxCellReads: 12}))).toThrow("Calculation limit");
  expect(runtime.read()).toBe(before);
});
