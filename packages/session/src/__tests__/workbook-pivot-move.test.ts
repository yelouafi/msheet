import {expect, it} from "vitest";
import {createWorkbookSession} from "../workbook-session";
import {getWorkbookPivotEditorReadModel} from "../workbook-pivot-editor";
async function fixture() {
  const session = createWorkbookSession({rows: 35, cols: 18}, () => {});
  await session.pasteText("Month\tSales\nJan\t10\nFeb\t20");
  await session.execute({kind: "pivot.create", name: "Report", sheetId: "sheet-1", anchor: {row: 6, col: 4},
    source: {kind: "range", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}}, fieldIds: ["month", "sales"], refreshPolicy: "manual"},
    definition: {rowFieldIds: ["month"], columnFieldIds: [], filters: [], measures: [{id: "sales", sourceFieldId: "sales", caption: "Sales", summarizeBy: "sum"}]}});
  session.select("sheet-1", {activeCell: {row: 6, col: 4}, ranges: [{start: {row: 6, col: 4}, end: {row: 6, col: 4}}]});
  const read = () => getWorkbookPivotEditorReadModel(session.snapshot(), "pivot-1")!;
  const command = (anchor: string, destinationSheetId = "sheet-1") => ({...read().placement.target!, destinationSheetId, anchor});
  return {session, read, command};
}
it("moves a report and its selection across sheets with exact undo and redo", async () => {
  const {session, read, command} = await fixture(); await session.execute({kind: "sheet.create", name: "Destination"});
  session.select("sheet-1", {activeCell: {row: 6, col: 4}, ranges: [{start: {row: 6, col: 4}, end: {row: 6, col: 4}}]});
  const before = session.snapshot(), beforeDocument = before.workbook.document();
  expect((await session.execute(command("C4", "sheet-2"))).status).toBe("committed");
  expect(read().report).toMatchObject({sheetId: "sheet-2", anchor: {row: 3, col: 2}});
  expect(session.snapshot()).toMatchObject({activeSheetId: "sheet-2", selection: {activeCell: {row: 3, col: 2}}});
  expect(session.snapshot().workbook.cell("sheet-2", {row: 4, col: 3})?.value).toEqual({kind: "number", value: 10});
  expect(session.snapshot().workbook.cell("sheet-1", {row: 7, col: 5})).toBeUndefined();
  const moved = session.snapshot().workbook.document();
  await session.undo(); expect(session.snapshot().workbook.document()).toEqual(beforeDocument);
  expect(session.snapshot().activeSheetId).toBe(before.activeSheetId); expect(session.snapshot().selection).toEqual(before.selection);
  await session.redo(); expect(session.snapshot().workbook.document()).toEqual(moved);
  expect(session.snapshot().selection.activeCell).toEqual({row: 3, col: 2}); session.dispose();
});
it("rejects occupied/source destinations, invalid references and stale moves atomically", async () => {
  const {session, read, command} = await fixture(), stale = command("K5");
  await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 12, col: 9, input: "Keep"}]});
  const before = session.snapshot();
  for (const anchor of ["J13", "A1", "A1:B2", "XFD999999", "Missing!A1", ""]) {
    expect((await session.execute(command(anchor))).status).toBe("rejected");
    expect(session.snapshot().workbook).toBe(before.workbook); expect(session.snapshot().selection).toEqual(before.selection);
  }
  expect(await session.execute(stale)).toMatchObject({status: "rejected", code: "staleRevision"});
  expect(read().placement.anchor).toBe("E7"); session.dispose();
});
it("disables protected destinations and rejects stale ownership", async () => {
  const {session, read, command} = await fixture(); await session.execute({kind: "sheet.create", name: "Protected"});
  const {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS} = await import("@msheet/core/protection");
  await session.execute({kind: "sheet.protect", sheetId: "sheet-2", definition: {permissions: {...DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS, pivotTables: false}}});
  expect(read().placement.destinations.find(sheet => sheet.id === "sheet-2")?.enabled).toBe(false);
  expect((await session.execute(command("C4", "sheet-2"))).status).toBe("rejected");
  expect((await session.execute({...command("K5"), sheetId: "sheet-2"})).status).toBe("rejected"); session.dispose();
});
it("duplicates retained reports, selects the copy and restores selection with undo", async () => {
  const {session, read} = await fixture();
  await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 1, input: "99"}]});
  const before = session.snapshot();
  const command = {...read().duplicateTarget!, destinationSheetId: "sheet-1", anchor: "K5", name: read().duplicateName};
  expect((await session.execute(command)).status).toBe("committed");
  expect(session.snapshot().workbook.pivotReports()).toHaveLength(2);
  expect(session.snapshot().selection.activeCell).toEqual({row: 4, col: 10});
  expect(session.snapshot().workbook.cell("sheet-1", {row: 5, col: 11})?.value).toEqual({kind: "number", value: 10});
  expect(await session.execute(command)).toMatchObject({status: "rejected", code: "staleRevision"});
  await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before.workbook.document()); expect(session.snapshot().selection).toEqual(before.selection); session.dispose();
});
