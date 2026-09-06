import { expect, it } from "vitest";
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
