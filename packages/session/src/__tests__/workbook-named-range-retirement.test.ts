import {afterEach, expect, it, vi} from "vitest";
vi.mock("../SpreadsheetSession", () => {throw Error("Name Manager contracts must use the current session");});
import {getNamedRangeStorageKey as key} from "@msheet/core/named-ranges";
import {createWorkbookSession, getWorkbookNamedRangeManagerReadModel as model, type WorkbookSession} from "../runtime";
const first = "sheet-1", scope = {kind: "workbook" as const}, sessions: WorkbookSession[] = [];
function setup() {const s = createWorkbookSession({rows: 20, cols: 10}, error => {throw error;}); sessions.push(s); return s;}
afterEach(() => {for (const s of sessions.splice(0)) s.dispose();});
async function create(s: WorkbookSession, name: string, reference = "='Sheet1'!$A$1") {
  return s.dispatchNamedRangeCommand({kind: "createNamedRange", name, reference, scope});
}
it("creates, renames, navigates, deletes and restores independently scoped names", async () => {
  const s = setup(); await s.pasteText("5"); await s.createSheet("Inputs");
  const other = s.snapshot().activeSheetId, local = {kind: "worksheet" as const, sheetId: other};
  s.selectCell(other, {row: 1, col: 1}); await s.pasteText("11"); s.selectCell(first, {row: 0, col: 0});
  expect(await create(s, "Rate", model(s.snapshot()).selectionReference)).toMatchObject({ok: true});
  expect(await s.dispatchNamedRangeCommand({kind: "createNamedRange", name: "Rate", reference: "='Inputs'!$B$2", scope: local})).toMatchObject({ok: true});
  for (const sheetId of [first, other]) expect((await s.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 1, input: "=Rate"}]})).status).toBe("committed");
  expect(s.snapshot().workbook.cell(first, {row: 0, col: 1})?.value).toEqual({kind: "number", value: 5});
  expect(s.snapshot().workbook.cell(other, {row: 0, col: 1})?.value).toEqual({kind: "number", value: 11});
  const item = model(s.snapshot()).items.find(item => item.scope.kind === "worksheet")!;
  expect(item).toMatchObject({name: "Rate", reference: "='Inputs'!$B$2", scopeSheetName: "Inputs"});
  expect(await s.dispatchNamedRangeCommand({kind: "updateNamedRange", id: item.id, name: "InputRate", reference: "='Inputs'!$B$2:$B$3", scope: local})).toMatchObject({ok: true});
  expect(s.snapshot().workbook.cell(other, {row: 0, col: 1})?.input).toBe("=InputRate");
  const id = key("InputRate", local);
  expect(await s.dispatchNamedRangeCommand({kind: "navigateToNamedRange", id})).toEqual({ok: true, id});
  expect(s.snapshot()).toMatchObject({activeSheetId: other, selection: {activeCell: {row: 1, col: 1}, ranges: [{start: {row: 1, col: 1}, end: {row: 2, col: 1}}]}});
  const before = s.snapshot().workbook.document(), depth = s.snapshot().history.undoDepth;
  expect(await s.dispatchNamedRangeCommand({kind: "deleteNamedRange", id})).toEqual({ok: true});
  const after = s.snapshot().workbook.document(); expect(s.snapshot().workbook.namedRanges[id]).toBeUndefined();
  expect(s.snapshot().history.undoDepth).toBe(depth + 1);
  await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before);
  await s.redo(); expect(s.snapshot().workbook.document()).toEqual(after);
});
it("rejects reserved names, unknown sheets and case-insensitive scope collisions", async () => {
  const s = setup();
  for (const name of ["A1", "RC", "R1C"]) {
    const before = s.snapshot(); expect(await create(s, name)).toEqual({ok: false, code: "invalidName"}); expect(s.snapshot()).toBe(before);
  }
  const before = s.snapshot(); expect(await create(s, "Valid", "Missing!A1")).toEqual({ok: false, code: "unknownSheet"}); expect(s.snapshot()).toBe(before);
  expect(await create(s, "Valid")).toMatchObject({ok: true});
  const created = s.snapshot(); expect(await create(s, "valid")).toEqual({ok: false, code: "duplicateName"}); expect(s.snapshot()).toBe(created);
});
it("rejects changing a local name's scope without rewriting formulas or values", async () => {
  const s = setup(); await s.pasteText("5"); expect(await create(s, "Rate")).toMatchObject({ok: true});
  await s.createSheet("Inputs"); const other = s.snapshot().activeSheetId, local = {kind: "worksheet" as const, sheetId: other};
  await s.pasteText("11\t=Rate");
  expect(await s.dispatchNamedRangeCommand({kind: "createNamedRange", name: "Rate", reference: "='Inputs'!$A$1", scope: local})).toMatchObject({ok: true});
  const before = s.snapshot(); expect(before.workbook.cell(other, {row: 0, col: 1})?.value).toEqual({kind: "number", value: 11});
  expect(await s.dispatchNamedRangeCommand({kind: "updateNamedRange", id: key("Rate", local), name: "InputRate", reference: "='Inputs'!$A$1", scope: {kind: "worksheet", sheetId: first}})).toEqual({ok: false, code: "scopeChangeNotAllowed"});
  expect(s.snapshot()).toBe(before); expect(s.snapshot().workbook.cell(other, {row: 0, col: 1})?.input).toBe("=Rate");
});
it("keeps deleted references visible and repairable with exact undo", async () => {
  const s = setup(); s.selectCell(first, {row: 2, col: 0}); await s.pasteText("25");
  expect(await create(s, "Budget", "A3")).toMatchObject({ok: true});
  expect((await s.execute({kind: "sheet.spliceAxis", sheetId: first, axis: "row", operation: "delete", index: 2, count: 1})).status).toBe("committed");
  const item = model(s.snapshot()).items.find(item => item.name === "Budget")!;
  expect(item).toMatchObject({reference: "=#REF!", hasReferenceError: true});
  const before = s.snapshot(); expect(await s.dispatchNamedRangeCommand({kind: "navigateToNamedRange", id: item.id})).toEqual({ok: false, code: "notFound"}); expect(s.snapshot()).toBe(before);
  expect(await s.dispatchNamedRangeCommand({kind: "updateNamedRange", id: item.id, name: "Budget", reference: "='Sheet1'!$A$1", scope})).toMatchObject({ok: true});
  expect(s.snapshot().workbook.namedRanges[item.id].referenceError).toBeUndefined();
  expect(model(s.snapshot()).items.find(candidate => candidate.id === item.id)).toMatchObject({reference: "='Sheet1'!$A$1", hasReferenceError: false});
  await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());
});
it("audits formula values, relative names, comments and table names with atomic batch deletion", async () => {
  const s = setup(); await s.pasteText("Region\nEast");
  expect((await s.execute({kind: "table.create", sheetId: first, start: {row: 0, col: 0}, end: {row: 1, col: 0}, name: "SalesTable"})).status).toBe("committed");
  expect(await s.dispatchNamedRangeCommand({kind: "createNamedRange", name: "TaxRate", reference: "=0.2", scope, comment: "FY26 planning rate"})).toMatchObject({ok: true});
  s.selectCell(first, {row: 3, col: 3}); await s.pasteText("9");
  expect((await s.execute({kind: "name.setFormula", name: "CurrentCell", sheetId: first, baseCell: {row: 0, col: 0}, refersTo: "=A1"})).status).toBe("committed");
  expect(model(s.snapshot()).items).toEqual(expect.arrayContaining([
    expect.objectContaining({kind: "definedName", name: "TaxRate", reference: "=0.2", value: "0.2", comment: "FY26 planning rate"}),
    expect.objectContaining({name: "CurrentCell", value: "9", hasError: false}),
    expect.objectContaining({kind: "tableName", managedBy: "table", name: "SalesTable", editable: true, definitionEditable: false, removable: false, value: "{...}"}),
  ]));
  const table = model(s.snapshot()).items.find(item => item.kind === "tableName")!;
  expect(await s.dispatchNamedRangeCommand({kind: "renameTableName", id: table.id, name: "RevenueTable"})).toMatchObject({ok: true});
  expect(Object.values(s.snapshot().workbook.tables)[0].name).toBe("RevenueTable");
  for (const name of ["FirstName", "SecondName"]) expect(await create(s, name)).toMatchObject({ok: true});
  const before = s.snapshot().workbook.document(), depth = s.snapshot().history.undoDepth;
  const ids = [key("FirstName"), key("SecondName")]; expect(await s.dispatchNamedRangeCommand({kind: "deleteNamedRanges", ids})).toEqual({ok: true});
  for (const id of ids) expect(s.snapshot().workbook.namedRanges[id]).toBeUndefined();
  const after = s.snapshot().workbook.document(); expect(s.snapshot().history.undoDepth).toBe(depth + 1);
  await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before); await s.redo(); expect(s.snapshot().workbook.document()).toEqual(after);
});
it("keeps explicit edge-to-edge rectangles finite and stores whole-axis shorthand as formulas", async () => {
  const s = setup();
  for (const [name, reference] of [["FullColumnRectangle", "A1:A20"], ["FullRowRectangle", "A1:J1"], ["FullGridRectangle", "A1:J20"]]) expect(await create(s, name, reference)).toMatchObject({ok: true});
  expect(Object.keys(s.snapshot().workbook.namedRanges)).toHaveLength(3);
  expect(s.snapshot().workbook.namedRanges[key("FullColumnRectangle")]).toEqual({name: "FullColumnRectangle", sheetId: first,
    start: {row: 0, col: 0}, end: {row: 19, col: 0}, scope});
  expect(s.snapshot().workbook.namedRanges[key("FullRowRectangle")]).toEqual({name: "FullRowRectangle", sheetId: first,
    start: {row: 0, col: 0}, end: {row: 0, col: 9}, scope});
  expect(s.snapshot().workbook.namedRanges[key("FullGridRectangle")]).toEqual({name: "FullGridRectangle", sheetId: first,
    start: {row: 0, col: 0}, end: {row: 19, col: 9}, scope});
  for (const [name, reference, expected, count] of [
    ["WholeColumns", "A:A", "='Sheet1'!$A:$A", 4], ["WholeRows", "1:1", "='Sheet1'!$1:$1", 5],
    ["QualifiedWholeColumns", "='Sheet1'!$A:$A", "='Sheet1'!$A:$A", 6],
    ["QualifiedWholeRows", "='Sheet1'!$1:$1", "='Sheet1'!$1:$1", 7],
  ] as const) {
    expect(await create(s, name, reference)).toEqual({ok: true, id: key(name)});
    expect(Object.keys(s.snapshot().workbook.namedRanges)).toHaveLength(count);
    expect(s.snapshot().workbook.namedRanges[key(name)]).toMatchObject({refersTo: expected,
      start: {row: 0, col: 0}, end: {row: 0, col: 0}});
    expect(await s.dispatchNamedRangeCommand({kind: "updateNamedRange", id: key("FullGridRectangle"), name: "FullGridRectangle", reference, scope})).toEqual({ok: true, id: key("FullGridRectangle")});
    expect(s.snapshot().workbook.namedRanges[key("FullGridRectangle")]).toMatchObject({refersTo: expected,
      start: {row: 0, col: 0}, end: {row: 0, col: 0}});
  }
});
