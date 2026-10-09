import { expect, it } from "vitest";
import { createSelection } from "@msheet/core/selection";
import { DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS } from "@msheet/core/protection";
import { createWorkbookSession } from "../workbook-session";
import { getWorkbookToolbarTableReadModel } from "../workbook-toolbar-table";
const sheetId = "sheet-1";

it("captures table style and removal descriptors across navigation with exact history", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  expect(getWorkbookToolbarTableReadModel(session.snapshot()).activeTable).toBeNull();
  expect((await session.execute({kind: "table.create", sheetId, start: {row: 0, col: 0}, end: {row: 2, col: 1}, name: "Sales"})).status).toBe("committed");
  const initial = getWorkbookToolbarTableReadModel(session.snapshot()), tableId = initial.activeTable!.id;
  expect(initial.styleOptions!.options.map(option => option.id)).toEqual(["headerRow", "totalRow", "bandedRows", "bandedColumns", "firstColumn", "lastColumn", "filterButton"]);
  const toggle = initial.styleOptions!.options.find(option => option.id === "bandedRows")!;
  expect(toggle.checked).toBe(true);
  await session.createSheet("Other");
  expect((await session.execute(toggle.command)).status).toBe("committed");
  expect(session.snapshot().workbook.tables[tableId].style?.bandedRows).toBe(false);
  expect(initial.activeTable!.style?.bandedRows).toBe(true);
  await session.undo(); expect(session.snapshot().workbook.tables[tableId].style?.bandedRows).toBe(true);
  await session.redo(); expect(session.snapshot().workbook.tables[tableId].style?.bandedRows).toBe(false);
  const beforeRemoval = session.snapshot().workbook.document();
  expect((await session.execute(initial.convertToRangeCommand!)).status).toBe("committed");
  expect(session.snapshot().workbook.tables[tableId]).toBeUndefined();
  expect(session.snapshot().workbook.cell(sheetId, {row: 0, col: 0})?.input).toBe("Column1");
  await session.undo(); expect(session.snapshot().workbook.document()).toEqual(beforeRemoval);
  session.dispose();
});

it("uses visible table bounds and disables protected options", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  await session.execute({kind: "table.create", sheetId, start: {row: 0, col: 0}, end: {row: 2, col: 1}});
  let model = getWorkbookToolbarTableReadModel(session.snapshot());
  await session.execute(model.styleOptions!.options.find(option => option.id === "headerRow")!.command);
  expect(getWorkbookToolbarTableReadModel(session.snapshot()).activeTable).toBeNull();
  session.select(sheetId, createSelection({row: 1, col: 0}));
  model = getWorkbookToolbarTableReadModel(session.snapshot());
  expect(model.styleOptions!.options.find(option => option.id === "filterButton")!.enabled).toBe(false);
  const total = model.styleOptions!.options.find(option => option.id === "totalRow")!;
  expect((await session.execute(total.command)).status).toBe("committed");
  expect(getWorkbookToolbarTableReadModel(session.snapshot()).styleOptions!.options.find(option => option.id === "totalRow")!.checked).toBe(true);
  session.beginEdit("draft"); expect(getWorkbookToolbarTableReadModel(session.snapshot()).activeTable).toBeNull(); session.cancelEdit();
  await session.execute({kind: "sheet.protect", sheetId, definition: {permissions: DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS}});
  model = getWorkbookToolbarTableReadModel(session.snapshot());
  expect(model.activeTable).not.toBeNull(); expect(model.enabled).toBe(false);
  expect(model.styleOptions!.options).toHaveLength(7);
  expect(model.styleOptions!.options.every(option => !option.enabled)).toBe(true);
  const before = session.snapshot();
  expect((await session.execute(total.command)).status).toBe("rejected"); expect(session.snapshot()).toBe(before);
  session.dispose();
});

it("selects edited table bands without overriding newer navigation", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  await session.execute({kind: "table.create", sheetId, start: {row: 0, col: 0}, end: {row: 2, col: 1}});
  session.select(sheetId, createSelection({row: 1, col: 1}));
  const before = session.snapshot();
  const insert = getWorkbookToolbarTableReadModel(before).columnEdits.find(option => option.id === "insertBefore")!;
  expect((await session.execute(insert.command)).status).toBe("committed");
  expect(session.snapshot().selection).toEqual({activeCell: {row: 0, col: 1}, ranges: [{start: {row: 0, col: 1}, end: {row: 2, col: 1}}]});
  await session.undo();
  expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
  expect(session.snapshot().selection).toEqual(before.selection);
  const next = getWorkbookToolbarTableReadModel(session.snapshot()).rowEdits.find(option => option.id === "insertAfter")!;
  const pending = session.execute(next.command);
  session.goTo("H8");
  expect((await pending).status).toBe("committed");
  // Row insertion moves the newer H8 cell to H9; it must not select the table band.
  expect(session.snapshot().selection.activeCell).toEqual({row: 8, col: 7});
  session.dispose();
});
