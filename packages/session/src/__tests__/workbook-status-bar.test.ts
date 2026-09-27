import { expect, it, vi } from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Status bar must not load the legacy engine");});
vi.mock("../SpreadsheetSession", () => {throw Error("Status bar must use the current session");});
import { createWorkbookSession } from "../workbook-session";
import { getWorkbookStatusBarReadModel } from "../workbook-status-bar";

it("summarizes large sparse selections and keeps captured session models stable", async () => {
  const session = createWorkbookSession({rows: 100_000, cols: 20}, () => {});
  await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
    {row: 0, col: 0, input: "5"}, {row: 99_999, col: 19, input: "7"},
  ]});
  session.select("sheet-1", {activeCell: {row: 0, col: 0}, ranges: [
    {start: {row: 0, col: 0}, end: {row: 99_999, col: 19}},
    {start: {row: 0, col: 0}, end: {row: 0, col: 0}},
  ]});
  const before = session.snapshot(), model = getWorkbookStatusBarReadModel(before);
  expect(model).toMatchObject({mode: "ready", selection: {sum: 12, average: 6, countNumbers: 2}});
  expect(Object.isFrozen(model.selection)).toBe(true);
  session.beginEdit("50");
  expect(getWorkbookStatusBarReadModel(session.snapshot()).mode).toBe("edit");
  await session.commitEdit();
  expect(getWorkbookStatusBarReadModel(before)).toEqual(model);
  expect(getWorkbookStatusBarReadModel(session.snapshot()).selection?.sum).toBe(57);
  session.dispose();
});

it("reports resource exhaustion without presenting partial totals and recovers on a smaller selection", async () => {
  const session = createWorkbookSession({rows: 3, cols: 1, calculationLimits: {maxArrayCells: 1}}, () => {});
  for (const row of [0, 1]) expect((await session.execute({kind: "cells.write", sheetId: "sheet-1",
    writes: [{row, col: 0, input: "5"}]})).status).toBe("committed");
  session.select("sheet-1", {activeCell: {row: 0, col: 0}, ranges: [{start: {row: 0, col: 0}, end: {row: 1, col: 0}}]});
  expect(getWorkbookStatusBarReadModel(session.snapshot())).toEqual({mode: "ready", selection: null, limitReached: true});
  session.select("sheet-1", {activeCell: {row: 0, col: 0}, ranges: [{start: {row: 0, col: 0}, end: {row: 0, col: 0}}]});
  expect(getWorkbookStatusBarReadModel(session.snapshot())).toMatchObject({selection: {sum: 5, countNumbers: 1}});
  expect(getWorkbookStatusBarReadModel(session.snapshot())).not.toHaveProperty("limitReached");
  session.dispose();
});

it("uses shared numeric formats and restores them with workbook history", async () => {
  const session = createWorkbookSession({}, () => {});
  await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
    {row: 0, col: 0, input: "0.25"}, {row: 1, col: 0, input: "0.75"}, {row: 2, col: 0, input: "text"},
  ]});
  session.select("sheet-1", {activeCell: {row: 0, col: 0}, ranges: [{start: {row: 0, col: 0}, end: {row: 2, col: 0}}]});
  expect((await session.execute({kind: "cells.format", sheetId: "sheet-1",
    writes: [0, 1].map(row => ({row, col: 0, format: {displayFormat: "0%"}}))})).status).toBe("committed");
  const before = getWorkbookStatusBarReadModel(session.snapshot());
  expect(before.selection).toMatchObject({sum: 1, countNonBlank: 3, displayFormat: "0%"});
  await session.execute({kind: "cells.format", sheetId: "sheet-1", writes: [{row: 1, col: 0, format: {displayFormat: "0.00"}}]});
  expect(getWorkbookStatusBarReadModel(session.snapshot()).selection).not.toHaveProperty("displayFormat");
  await session.undo();
  expect(getWorkbookStatusBarReadModel(session.snapshot())).toEqual(before);
  session.dispose();
});


it("summarizes mixed values, formula results, errors, text-only and blank selections", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {}), id = "sheet-1";
  const select = (start: number, end = start) => session.select(id, {activeCell: {row: start, col: 0}, ranges: [{start: {row: start, col: 0}, end: {row: end, col: 0}}]});
  try {
    await session.pasteText("10\n20\nNorth"); select(0, 2);
    expect(getWorkbookStatusBarReadModel(session.snapshot())).toEqual({mode: "ready", selection: {average: 15, countNonBlank: 3, countNumbers: 2, maximum: 20, minimum: 10, sum: 30}});
    session.beginEdit("10"); expect(getWorkbookStatusBarReadModel(session.snapshot()).mode).toBe("edit"); session.cancelEdit();
    await session.execute({kind: "cells.write", sheetId: id, writes: [
      {row: 0, col: 0, input: "North"}, {row: 1, col: 0, input: "=1+2"}, {row: 2, col: 0, input: "=1/0"}, {row: 4, col: 0, input: "5"}]});
    select(0, 4); expect(getWorkbookStatusBarReadModel(session.snapshot()).selection).toEqual({average: 4, countNonBlank: 4, countNumbers: 2, maximum: 5, minimum: 3, sum: 8});
    select(0); expect(getWorkbookStatusBarReadModel(session.snapshot()).selection).toEqual({average: null, countNonBlank: 1, countNumbers: 0, maximum: null, minimum: null, sum: null});
    select(3); expect(getWorkbookStatusBarReadModel(session.snapshot()).selection).toBeNull();
  } finally {session.dispose();}
});
it("counts overlapping and disjoint ranges only once per cell", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {}), id = "sheet-1";
  try {
    await session.pasteText("2\t\tEast\n4\n8");
    const range = (row: number, end: number, col = 0) => ({start: {row, col}, end: {row: end, col}});
    session.select(id, {activeCell: {row: 0, col: 0}, ranges: [range(0, 1), range(1, 2), range(0, 0, 2)]});
    expect(getWorkbookStatusBarReadModel(session.snapshot()).selection).toEqual({average: 14 / 3, countNonBlank: 4, countNumbers: 3, maximum: 8, minimum: 2, sum: 14});
  } finally {session.dispose();}
});
it("returns the exact sparse total within a mostly empty selected grid", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {}), id = "sheet-1";
  try {
    await session.execute({kind: "cells.write", sheetId: id, writes: [{row: 1, col: 1, input: "7"}]});
    session.select(id, {activeCell: {row: 0, col: 0}, ranges: [{start: {row: 0, col: 0}, end: {row: 19, col: 9}}]});
    expect(getWorkbookStatusBarReadModel(session.snapshot()).selection).toEqual({average: 7, countNonBlank: 1, countNumbers: 1, maximum: 7, minimum: 7, sum: 7});
  } finally {session.dispose();}
});
it("suppresses partial totals when more than ten thousand populated cells are selected", async () => {
  const session = createWorkbookSession({rows: 20_000, cols: 2}, () => {}), id = "sheet-1";
  try {
    expect((await session.execute({kind: "cells.write", sheetId: id, writes: Array.from({length: 10_001}, (_, row) => ({row, col: 1, input: "1"}))})).status).toBe("committed");
    session.select(id, {activeCell: {row: 0, col: 0}, ranges: [{start: {row: 0, col: 0}, end: {row: 19_999, col: 1}}]});
    expect(getWorkbookStatusBarReadModel(session.snapshot())).toEqual({limitReached: true, mode: "ready", selection: null});
  } finally {session.dispose();}
});
