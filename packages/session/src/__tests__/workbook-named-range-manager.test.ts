import {expect, it} from "vitest";
import {createSelection} from "@msheet/core/selection";
import {getNamedRangeStorageKey} from "@msheet/core/named-ranges";
import {createWorkbookSession} from "../workbook-session";
import {getWorkbookNamedRangeManagerReadModel} from "../workbook-named-range-manager";

const sheetId = "sheet-1", cell = {row: 0, col: 0};

it("describes exact global and local names, values, ranges and editing availability", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  expect((await session.execute({kind: "name.setFormula", sheetId, baseCell: cell, name: "Rate", refersTo: "=2", comment: "Global"})).status).toBe("committed");
  expect((await session.execute({kind: "name.setFormula", sheetId, baseCell: cell, name: "Rate", refersTo: "=7", scope: {kind: "worksheet", sheetId}})).status).toBe("committed");
  expect((await session.execute({kind: "name.setRange", sheetId, name: "Area", start: cell, end: {row: 1, col: 1}})).status).toBe("committed");
  const before = getWorkbookNamedRangeManagerReadModel(session.snapshot());
  expect(before.selectionReference).toBe("='Sheet1'!$A$1");
  expect(before.items.filter(item => item.name === "Rate")).toMatchObject([
    {value: "2", comment: "Global", scope: {kind: "workbook"}, navigable: false},
    {value: "7", scope: {kind: "worksheet", sheetId}, scopeSheetName: "Sheet1"},
  ]);
  expect(before.items.find(item => item.name === "Area")).toMatchObject({reference: "='Sheet1'!$A$1:$B$2", value: "{...}", navigable: true});
  expect(Object.isFrozen(before.items[0])).toBe(true);
  session.beginEdit("draft");
  const editing = getWorkbookNamedRangeManagerReadModel(session.snapshot());
  expect(editing.enabled).toBe(false);
  expect(editing.items).toHaveLength(3);
  expect(editing.items.every(item => !item.editable && !item.removable && !item.navigable)).toBe(true);
  expect(before.enabled).toBe(true);
  session.dispose();
});

it("distinguishes formula errors from exhausted read budgets and preserves disjoint selection", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10, calculationLimits: {maxArrayCells: 3}}, () => {});
  expect((await session.execute({kind: "name.setRange", sheetId, name: "Huge", start: cell, end: {row: 9, col: 9}})).status).toBe("committed");
  // The range holds a value in its last row: blank rows past the used ones cost nothing.
  expect((await session.execute({kind: "cells.write", sheetId, writes: [{row: 9, col: 9, input: "1"}]})).status).toBe("committed");
  expect((await session.execute({kind: "name.setFormula", sheetId, baseCell: cell, name: "Broken", refersTo: "=1/0"})).status).toBe("committed");
  const selection = {...createSelection(cell), ranges: [{start: cell, end: cell}, {start: {row: 1, col: 1}, end: {row: 1, col: 1}}]};
  session.select(sheetId, selection);
  const model = getWorkbookNamedRangeManagerReadModel(session.snapshot());
  expect(model.selectionReference).toBe("");
  expect(model.items.find(item => item.id === getNamedRangeStorageKey("Huge"))).toMatchObject({value: "", valueUnavailable: true, hasError: false});
  expect(model.items.find(item => item.name === "Broken")).toMatchObject({value: "#DIV/0!", valueUnavailable: false, hasError: true});
  expect(session.snapshot().selection.ranges).toEqual(selection.ranges);
  session.dispose();
});

it("includes table names with table-owned definition and removal constraints", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  expect((await session.execute({kind: "table.create", sheetId, start: cell, end: {row: 2, col: 1}})).status).toBe("committed");
  const table = Object.values(session.snapshot().workbook.tables)[0];
  const model = getWorkbookNamedRangeManagerReadModel(session.snapshot());
  expect(model.items).toMatchObject([{id: `table:${table.id}`, kind: "tableName", managedBy: "table", name: table.name,
    editable: true, definitionEditable: false, removable: false, navigable: true, reference: "='Sheet1'!$A$1:$B$3"}]);
  session.dispose();
});
