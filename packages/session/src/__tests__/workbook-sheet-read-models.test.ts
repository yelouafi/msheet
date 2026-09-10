import { expect, it } from "vitest";
import { createWorkbookSession } from "../workbook-session";
import { getWorkbookSheetTabsReadModel, getWorkbookSheetTabColorReadModel, getWorkbookMoveCopySheetReadModel } from "../workbook-sheet-read-models";

it("derives owned sheet tabs, hidden sheets and workbook-position indexes from one version", async () => {
  const session = createWorkbookSession({}, () => {});
  for (const name of ["Hidden", "Last"]) expect((await session.execute({kind: "sheet.create", name})).status).toBe("committed");
  await session.execute({kind: "sheet.setVisibility", sheetId: "sheet-2", visibility: "hidden"});
  await session.execute({kind: "sheet.setTabColor", sheetId: "sheet-3", color: "#ff0000"});
  session.activateSheet("sheet-3");
  const before = session.snapshot(), tabs = getWorkbookSheetTabsReadModel(before);
  expect(tabs).toMatchObject({activeSheetId: "sheet-3", canHideSheet: true,
    sheetTabs: [{id: "sheet-1"}, {id: "sheet-3", name: "Last", color: "#ff0000"}],
    hiddenSheets: [{id: "sheet-2", name: "Hidden"}]});
  expect(Object.isFrozen(tabs.sheetTabs[1])).toBe(true);
  expect(getWorkbookMoveCopySheetReadModel(before, "sheet-3")).toMatchObject({canMove: true, defaultTargetIndex: 0,
    positions: [{beforeSheetId: "sheet-1", targetIndex: 0}, {beforeSheetId: "sheet-3", targetIndex: 2}, {targetIndex: 3}]});
  expect(getWorkbookMoveCopySheetReadModel(before, "sheet-2")).toBeNull();
  expect(getWorkbookSheetTabColorReadModel(before, "missing")).toBeNull();
  expect(getWorkbookSheetTabColorReadModel(before, "sheet-3")).toEqual({sheetId: "sheet-3", sheetName: "Last", color: "#ff0000"});
  await session.execute({kind: "sheet.setVisibility", sheetId: "sheet-3", visibility: "hidden"});
  expect(getWorkbookSheetTabsReadModel(session.snapshot())).toMatchObject({activeSheetId: "sheet-1", canHideSheet: false});
  expect(getWorkbookMoveCopySheetReadModel(session.snapshot(), "sheet-1")).toMatchObject({canMove: false, defaultTargetIndex: 3});
  expect(getWorkbookSheetTabsReadModel(before)).toEqual(tabs);
  await session.undo();
  expect(getWorkbookSheetTabsReadModel(session.snapshot())).toEqual(tabs);
  session.dispose();
});

it("updates move destinations after reordering and restores them on undo", async () => {
  const session = createWorkbookSession({}, () => {});
  await session.execute({kind: "sheet.create", name: "Second"});
  const before = getWorkbookMoveCopySheetReadModel(session.snapshot(), "sheet-1");
  expect(before?.defaultTargetIndex).toBe(2);
  await session.execute({kind: "sheet.reorder", sheetIds: ["sheet-2", "sheet-1"]});
  expect(getWorkbookMoveCopySheetReadModel(session.snapshot(), "sheet-1")).toMatchObject({defaultTargetIndex: 0,
    positions: [{beforeSheetId: "sheet-2", targetIndex: 0}, {beforeSheetId: "sheet-1", targetIndex: 1}, {targetIndex: 2}]});
  await session.undo();
  expect(getWorkbookMoveCopySheetReadModel(session.snapshot(), "sheet-1")).toEqual(before);
  session.dispose();
});

it("dispatches captured move destinations by identity after intervening creation and reorder", async () => {
  const session = createWorkbookSession({}, () => {});
  await session.createSheet("Second");
  await session.createSheet("Third");
  const model = getWorkbookMoveCopySheetReadModel(session.snapshot(), "sheet-3")!;
  const command = model.positions.find(position => position.beforeSheetId === "sheet-2")!.moveCommand;
  expect(command).toEqual({kind: "sheet.moveBefore", sheetId: "sheet-3", beforeSheetId: "sheet-2"});
  expect(Object.isFrozen(command)).toBe(true);
  expect(model.defaultMoveCommand).toEqual({kind: "sheet.moveBefore", sheetId: "sheet-3", beforeSheetId: "sheet-1"});
  await session.execute({kind: "sheet.create", name: "Fourth", index: 0});
  await session.moveSheetBefore("sheet-2", "sheet-1");
  const before = session.snapshot();
  expect((await session.execute(command)).status).toBe("committed");
  expect(session.snapshot().workbook.sheets.map(sheet => sheet.id)).toEqual(["sheet-4", "sheet-3", "sheet-2", "sheet-1"]);
  await session.undo();
  expect(session.snapshot().workbook.sheets).toEqual(before.workbook.sheets);
  await session.execute({kind: "sheet.delete", sheetId: "sheet-2"});
  const deleted = session.snapshot();
  expect(await session.execute(command)).toMatchObject({status: "rejected", code: "missingDestinationSheet"});
  expect(session.snapshot()).toBe(deleted);
  session.dispose();
});

it("defaults the final visible sheet to the first visible destination past hidden leading sheets", async () => {
  const session = createWorkbookSession({}, () => {});
  await session.createSheet("Second"); await session.createSheet("Third");
  await session.execute({kind: "sheet.setVisibility", sheetId: "sheet-1", visibility: "hidden"});
  const model = getWorkbookMoveCopySheetReadModel(session.snapshot(), "sheet-3")!;
  expect(model.defaultMoveCommand).toEqual({kind: "sheet.moveBefore", sheetId: "sheet-3", beforeSheetId: "sheet-2"});
  await session.execute(model.defaultMoveCommand);
  expect(getWorkbookSheetTabsReadModel(session.snapshot()).sheetTabs.map(sheet => sheet.id)).toEqual(["sheet-3", "sheet-2"]);
  session.dispose();
});

it("dispatches owned copy destinations through session activation and history", async () => {
  const session = createWorkbookSession({}, () => {});
  await session.createSheet("Second");
  const model = getWorkbookMoveCopySheetReadModel(session.snapshot(), "sheet-1")!;
  const command = model.positions.find(position => position.beforeSheetId === "sheet-2")!.copyCommand;
  expect(command).toEqual({kind: "session.duplicateSheet", sheetId: "sheet-1", beforeSheetId: "sheet-2"});
  expect(Object.isFrozen(command)).toBe(true);
  expect(model.defaultCopyCommand).toEqual({kind: "session.duplicateSheet", sheetId: "sheet-1", beforeSheetId: null});
  await session.createSheet("Third", 0);
  const before = session.snapshot();
  expect((await session.execute(command)).status).toBe("committed");
  expect(session.snapshot().workbook.sheets.map(sheet => sheet.id)).toEqual(["sheet-3", "sheet-1", "sheet-4", "sheet-2"]);
  expect(session.snapshot().activeSheetId).toBe("sheet-4");
  await session.undo();
  expect(session.snapshot().activeSheetId).toBe(before.activeSheetId);
  expect(session.snapshot().workbook.sheets).toEqual(before.workbook.sheets);
  await session.execute({kind: "sheet.delete", sheetId: "sheet-2"});
  const deleted = session.snapshot();
  expect(await session.execute(command)).toMatchObject({status: "rejected", code: "missingSheet"});
  expect(session.snapshot()).toBe(deleted);
  session.dispose();
});

it("suggests an unused default name including hidden and case-insensitive names", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  await session.createSheet("sHeEt2");
  const id = session.snapshot().activeSheetId;
  await session.execute({kind: "sheet.setVisibility", sheetId: id, visibility: "hidden"});
  expect(getWorkbookSheetTabsReadModel(session.snapshot()).suggestedNewSheetName).toBe("Sheet3");
  session.dispose();
});

it("derives sheet management commands in visible order across hidden sheets", async () => {
  const {getWorkbookSheetManagementReadModel} = await import("../workbook-sheet-read-models");
  const session = createWorkbookSession({}, () => {});
  await session.createSheet("Hidden"); await session.createSheet("Last");
  await session.execute({kind: "sheet.setVisibility", sheetId: "sheet-2", visibility: "hidden"});
  session.activateSheet("sheet-1");
  const model = getWorkbookSheetManagementReadModel(session.snapshot())!;
  expect(model.moveLeftCommand).toBeNull(); expect(model.moveRightCommand).toEqual({kind: "sheet.moveBefore", sheetId: "sheet-1", beforeSheetId: null});
  expect(model.hiddenSheets.map(sheet => sheet.id)).toEqual(["sheet-2"]);
  await session.execute(model.moveRightCommand!);
  expect(getWorkbookSheetTabsReadModel(session.snapshot()).sheetTabs.map(sheet => sheet.id)).toEqual(["sheet-3", "sheet-1"]);
  session.beginEdit("draft"); expect(getWorkbookSheetManagementReadModel(session.snapshot())?.enabled).toBe(false);
  session.dispose();
});
it("protects the last visible sheet from deletion and exposes the authored tab color", async () => {
  const {getWorkbookSheetManagementReadModel} = await import("../workbook-sheet-read-models");
  const session = createWorkbookSession({}, () => {});
  expect(getWorkbookSheetManagementReadModel(session.snapshot())?.deleteCommand).toBeNull();
  await session.createSheet("Other");
  await session.execute({kind: "sheet.setTabColor", sheetId: "sheet-2", color: "#ff0000"});
  const model = getWorkbookSheetManagementReadModel(session.snapshot())!;
  expect(model.deleteCommand).toEqual({kind: "sheet.delete", sheetId: "sheet-2"}); expect(model.color).toBe("#ff0000");
  session.dispose();
});
it("targets visible inactive sheets without changing activation or selection", async () => {
  const {getWorkbookSheetManagementReadModel} = await import("../workbook-sheet-read-models");
  const session = createWorkbookSession({}, () => {});
  await session.createSheet("Other"); session.goTo("C3");
  const before = session.snapshot();
  const model = getWorkbookSheetManagementReadModel(before, "sheet-1")!;
  expect(model.renameCommand).toEqual({kind: "sheet.rename", sheetId: "sheet-1", name: "Sheet1"});
  expect(model.deleteCommand).toEqual({kind: "sheet.delete", sheetId: "sheet-1"});
  expect(model.moveLeftCommand).toBeNull();
  expect(model.moveRightCommand).toEqual({kind: "sheet.moveBefore", sheetId: "sheet-1", beforeSheetId: null});
  expect(session.snapshot()).toBe(before);
  await session.execute(model.hideCommand!);
  expect(session.snapshot().activeSheetId).toBe("sheet-2");
  expect(session.snapshot().selection.activeCell).toEqual({row: 2, col: 2});
  expect(getWorkbookSheetManagementReadModel(session.snapshot(), "sheet-1")).toBeNull();
  expect(getWorkbookSheetManagementReadModel(session.snapshot(), "missing")).toBeNull();
  session.dispose();
});
