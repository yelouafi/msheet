import { expect, it } from "vitest";
import { createSelection } from "@msheet/core/selection";
import { DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS } from "@msheet/core/protection";
import { createWorkbookSession } from "../workbook-session";
import { getWorkbookToolbarFilterReadModel } from "../workbook-toolbar-filter";
const sheetId = "sheet-1", range = {start: {row: 0, col: 0}, end: {row: 2, col: 0}};

it("creates a filter from the current region and removes captured range owners atomically", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "Header"}, {row: 1, col: 0, input: "A"}, {row: 2, col: 0, input: "B"}]});
  let model = getWorkbookToolbarFilterReadModel(session.snapshot());
  expect(model.range).toEqual(range); expect(model.primary.state).toBe("createFilter");
  expect((await session.execute(model.primary.command!)).status).toBe("committed");
  expect((await session.execute({kind: "filter.set", target: {kind: "range", sheetId, filterId: "second"}, range,
    criteria: {0: {type: "oneOf", values: ["A"]}}})).status).toBe("committed");
  model = getWorkbookToolbarFilterReadModel(session.snapshot());
  expect(model.primary.active).toBe(true); expect(model.primary.state).toBe("clearFilter");
  expect(session.snapshot().workbook.sheet(sheetId).filteredRows[2]).toBe(true);
  const before = session.snapshot().workbook.document();
  await session.createSheet("Other");
  expect((await session.execute(model.primary.command!)).status).toBe("committed");
  expect(session.snapshot().workbook.sheet(sheetId).filters).toEqual({});
  expect(session.snapshot().workbook.sheet(sheetId).filteredRows).toEqual({});
  expect(session.snapshot().activeSheetId).not.toBe(sheetId);
  await session.undo();
  expect(session.snapshot().workbook.sheet(sheetId).filters).toEqual(before.sheets[sheetId].filters);
  await session.redo(); expect(session.snapshot().workbook.sheet(sheetId).filters).toEqual({});
  session.dispose();
});

it("handles empty, explicit and multiple selections, editing, protection and read limits", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  expect(getWorkbookToolbarFilterReadModel(session.snapshot()).primary.command).toBeNull();
  const selection = {...createSelection({row: 0, col: 0}), ranges: [range]};
  session.select(sheetId, selection);
  expect(getWorkbookToolbarFilterReadModel(session.snapshot()).primary.enabled).toBe(true);
  session.select(sheetId, {...selection, ranges: [range, {start: {row: 5, col: 0}, end: {row: 6, col: 0}}]});
  expect(getWorkbookToolbarFilterReadModel(session.snapshot()).canCreateFilter).toBe(false);
  session.select(sheetId, selection); session.beginEdit("draft");
  expect(getWorkbookToolbarFilterReadModel(session.snapshot()).primary.state).toBe("editingUnavailable");
  session.cancelEdit();
  await session.execute({kind: "sheet.protect", sheetId, definition: {permissions: {...DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS, autoFilter: true}}});
  expect(getWorkbookToolbarFilterReadModel(session.snapshot()).primary.enabled).toBe(false);
  session.dispose();
  const limited = createWorkbookSession({rows: 10, cols: 10, calculationLimits: {maxCellReads: 1}}, () => {});
  const model = getWorkbookToolbarFilterReadModel(limited.snapshot());
  expect(model.limitReached).toBe(true); expect(model.primary.enabled).toBe(false);
  limited.dispose();
});

it("removes range filters without removing table filters, and disables protected removal", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 3, input: "Table"}, {row: 1, col: 3, input: "A"}, {row: 2, col: 3, input: "B"}]});
  await session.execute({kind: "table.create", sheetId, start: {row: 0, col: 3}, end: {row: 2, col: 3}, name: "Sales"});
  const tableId = Object.keys(session.snapshot().workbook.tables)[0];
  expect((await session.execute({kind: "filter.set", target: {kind: "table", sheetId, tableId}, criteria: {3: {type: "oneOf", values: ["A"]}}})).status).toBe("committed");
  expect(getWorkbookToolbarFilterReadModel(session.snapshot()).canClearFilters).toBe(false);
  await session.execute({kind: "filter.set", target: {kind: "range", sheetId}, range, criteria: {}});
  const removal = getWorkbookToolbarFilterReadModel(session.snapshot()).primary.command!;
  expect((await session.execute(removal)).status).toBe("committed");
  expect(session.snapshot().workbook.tables[tableId].filter?.criteria).toEqual({3: {type: "oneOf", values: ["A"]}});
  expect(session.snapshot().workbook.sheet(sheetId).filteredRows[2]).toBe(true);
  await session.undo();
  await session.execute({kind: "sheet.protect", sheetId, definition: {permissions: {...DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS, autoFilter: true}}});
  const model = getWorkbookToolbarFilterReadModel(session.snapshot());
  expect(model.primary.active).toBe(true); expect(model.primary.enabled).toBe(false);
  const before = session.snapshot();
  expect(await session.execute(removal)).toMatchObject({status: "rejected", code: "worksheetProtected"});
  expect(session.snapshot()).toBe(before);
  session.dispose();
});
