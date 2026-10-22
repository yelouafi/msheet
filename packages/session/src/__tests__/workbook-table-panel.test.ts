import {expect, it} from "vitest";
import {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS} from "@msheet/core/protection";
import {createWorkbookSession} from "../workbook-session";
import {getWorkbookTablePanelReadModel, resolveWorkbookTablePanelResize} from "../workbook-table-panel";
const sheetId = "sheet-1";

async function fixture() {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  await session.pasteText("Region\tSales\nNorth\t10\nSouth\t20");
  expect((await session.execute({kind: "table.create", sheetId, start: {row: 0, col: 0}, end: {row: 2, col: 1}, name: "Sales"})).status).toBe("committed");
  return {session, tableId: Object.keys(session.snapshot().workbook.tables)[0]};
}

it("describes the captured table wherever the selection is, on any sheet", async () => {
  const {session, tableId} = await fixture();
  session.goTo("H9");
  await session.createSheet("Other");
  expect(session.snapshot().activeSheetId).toBe("sheet-2");
  const model = getWorkbookTablePanelReadModel(session.snapshot(), tableId)!;
  expect(model).toMatchObject({tableId, name: "Sales", sheetId, sheetName: "Sheet1", rangeText: "A1:B3", enabled: true});
  const columnIds = session.snapshot().workbook.tables[tableId].columns.map(column => column.id);
  expect(columnIds).toHaveLength(2);
  expect(model.columns).toEqual([{id: columnIds[0], name: "Region"}, {id: columnIds[1], name: "Sales"}]);
  expect(model.styleOptions.map(option => [option.id, option.checked, option.enabled])).toEqual([
    ["headerRow", true, true], ["totalRow", false, true], ["bandedRows", true, true], ["bandedColumns", false, true],
    ["firstColumn", false, true], ["lastColumn", false, true], ["filterButton", true, true]]);
  expect(model.convertToRangeCommand).toEqual({kind: "table.convertToRange", tableId, hiddenHeaderPolicy: "reveal"});
  session.dispose();
});

it("is null once the table is converted to a range, and back after undo", async () => {
  const {session, tableId} = await fixture();
  const model = getWorkbookTablePanelReadModel(session.snapshot(), tableId)!;
  expect((await session.execute(model.convertToRangeCommand!)).status).toBe("committed");
  expect(getWorkbookTablePanelReadModel(session.snapshot(), tableId)).toBeNull();
  expect(getWorkbookTablePanelReadModel(session.snapshot(), "table-404")).toBeNull();
  await session.undo();
  expect(getWorkbookTablePanelReadModel(session.snapshot(), tableId)?.name).toBe("Sales");
  session.dispose();
});

it("disables every edit on a protected sheet", async () => {
  const {session, tableId} = await fixture();
  await session.execute({kind: "sheet.protect", sheetId, definition: {permissions: DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS}});
  const model = getWorkbookTablePanelReadModel(session.snapshot(), tableId)!;
  expect(model.enabled).toBe(false);
  expect(model.convertToRangeCommand).toBeNull();
  expect(model.styleOptions).toHaveLength(7);
  expect(model.styleOptions.every(option => !option.enabled)).toBe(true);
  session.dispose();
});

it("a live style toggle is one history entry and undo restores the exact table", async () => {
  const {session, tableId} = await fixture();
  const before = session.snapshot(), banded = getWorkbookTablePanelReadModel(before, tableId)!.styleOptions.find(option => option.id === "bandedColumns")!;
  expect((await session.execute(banded.command)).status).toBe("committed");
  expect(session.snapshot().history.undoDepth).toBe(before.history.undoDepth + 1);
  expect(getWorkbookTablePanelReadModel(session.snapshot(), tableId)!.styleOptions.find(option => option.id === "bandedColumns")!.checked).toBe(true);
  await session.undo();
  expect(session.snapshot().workbook.tables[tableId]).toEqual(before.workbook.tables[tableId]);
  session.dispose();
});

it("resolves the panel's resize range on the table's sheet, keeping the table's top-left cell", async () => {
  const {session, tableId} = await fixture();
  await session.createSheet("Other");
  const snapshot = session.snapshot(), revision = snapshot.workbook.revision;
  expect(resolveWorkbookTablePanelResize(snapshot, tableId, "A1:C5")).toEqual({ok: true,
    command: {kind: "session.resizeTable", tableId, expectedRevision: revision, end: {row: 4, col: 2}}});
  // Resolved on the table's sheet even while another sheet is active; its own sheet may be named.
  expect(snapshot.activeSheetId).toBe("sheet-2");
  expect(resolveWorkbookTablePanelResize(snapshot, tableId, "=Sheet1!$A$1:$B$2")).toMatchObject({ok: true, command: {end: {row: 1, col: 1}}});
  expect(resolveWorkbookTablePanelResize(snapshot, tableId, "B1:C5")).toEqual({ok: false, code: "movedStart", start: "A1"});
  for (const reference of ["", "nope", "Other!A1:C5", "'Missing'!A1:B2"])
    expect(resolveWorkbookTablePanelResize(snapshot, tableId, reference)).toEqual({ok: false, code: "invalidReference"});
  expect(resolveWorkbookTablePanelResize(snapshot, "missing", "A1:C5")).toEqual({ok: false, code: "invalidReference"});
  session.dispose();
});
