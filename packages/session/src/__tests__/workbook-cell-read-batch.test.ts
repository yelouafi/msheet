import { expect, it } from "vitest";
import { createWorkbookSession } from "../workbook-session";
import { getWorkbookCellReadModel, getWorkbookCellReadModels } from "../workbook-cell-read-model";
const sheetId = "sheet-1";

it("expands intersecting merges and emits each anchor once in row-major order", async () => {
  const session = createWorkbookSession({rows: 8, cols: 8}, () => {});
  await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "Title"}, {row: 1, col: 2, input: "=2*3"}]});
  await session.execute({kind: "cells.merge", sheetId, range: {start: {row: 0, col: 0}, end: {row: 1, col: 1}}, mode: "all", coveredContent: "reject"});
  const snapshot = session.snapshot();
  const models = getWorkbookCellReadModels(snapshot, {topLeft: {row: 1, col: 1}, bottomRight: {row: 1, col: 2}});
  expect(models.map(model => model.coord)).toEqual([{row: 0, col: 0}, {row: 0, col: 2}, {row: 1, col: 2}]);
  for (const model of models) expect(model).toEqual(getWorkbookCellReadModel(snapshot, model.coord));
  expect(models.map(model => model.display.text)).toEqual(["Title", "", "6"]);
  expect(Object.isFrozen(models)).toBe(true);
  session.dispose();
});

it("caches captured batches with bounded retention and isolates later session state", () => {
  const session = createWorkbookSession({rows: 200, cols: 2}, () => {});
  const bounds = {topLeft: {row: 0, col: 0}, bottomRight: {row: 0, col: 0}};
  const captured = session.snapshot(), first = getWorkbookCellReadModels(captured, bounds);
  expect(getWorkbookCellReadModels(captured, bounds)).toBe(first);
  session.navigate("down");
  expect(getWorkbookCellReadModels(session.snapshot(), bounds)[0].isActive).toBe(false);
  expect(getWorkbookCellReadModels(captured, bounds)[0].isActive).toBe(true);
  for (let row = 1; row <= 128; row++) getWorkbookCellReadModels(captured, {topLeft: {row, col: 0}, bottomRight: {row, col: 0}});
  const reread = getWorkbookCellReadModels(captured, bounds);
  expect(reread).not.toBe(first); expect(reread).toEqual(first);
  session.dispose();
});

it("applies region limits after merge expansion and rejects invalid coordinates without publishing", async () => {
  const session = createWorkbookSession({rows: 8, cols: 8, calculationLimits: {maxArrayCells: 6}}, () => {});
  for (const col of [0, 2]) expect((await session.execute({kind: "cells.merge", sheetId,
    range: {start: {row: 0, col}, end: {row: 1, col: col + 1}}, mode: "all", coveredContent: "reject"})).status).toBe("committed");
  const snapshot = session.snapshot();
  expect(() => getWorkbookCellReadModels(snapshot, {topLeft: {row: 1, col: 1}, bottomRight: {row: 1, col: 2}})).toThrow("maxArrayCells");
  expect(() => getWorkbookCellReadModels(snapshot, {topLeft: {row: -1, col: 0}, bottomRight: {row: 1, col: 1}})).toThrow(RangeError);
  expect(() => getWorkbookCellReadModels(snapshot, {topLeft: {row: 0, col: 0}, bottomRight: {row: 8, col: 0}})).toThrow(RangeError);
  expect(session.snapshot()).toBe(snapshot);
  expect(getWorkbookCellReadModels(snapshot, {topLeft: {row: 3, col: 0}, bottomRight: {row: 2, col: 0}}).map(model => model.coord.row)).toEqual([2, 3]);
  session.dispose();
});

it("carries the same checkbox semantics through merged individual and batch reads", async () => {
  const session = createWorkbookSession({rows: 4, cols: 4}, () => {});
  await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "TRUE"}]});
  await session.execute({kind: "cells.merge", sheetId, range: {start: {row: 0, col: 0}, end: {row: 1, col: 1}}, mode: "all", coveredContent: "reject"});
  await session.execute({kind: "dataValidation.create", sheetId, definition: {ranges: [{start: {row: 0, col: 0}, end: {row: 1, col: 1}}],
    condition: {kind: "boolean"}, allowBlank: true, invalidBehavior: "reject"}});
  const snapshot = session.snapshot();
  const single = getWorkbookCellReadModel(snapshot, {row: 1, col: 1});
  const batch = getWorkbookCellReadModels(snapshot, {topLeft: {row: 1, col: 1}, bottomRight: {row: 1, col: 1}});
  expect(single.checkbox).toMatchObject({state: "checked", coord: {row: 0, col: 0}});
  expect(batch).toHaveLength(1);
  expect(batch[0].checkbox).toEqual(single.checkbox);
  session.dispose();
});

it("reuses content across navigation and editing while updating decorations and invalidating edits", async () => {
  const session = createWorkbookSession({rows: 4, cols: 4}, () => {});
  try {
    await session.pasteText("first\tsecond");
    const bounds = {topLeft: {row: 0, col: 0}, bottomRight: {row: 0, col: 1}};
    const before = getWorkbookCellReadModels(session.snapshot(), bounds);
    await session.selectCell(sheetId, {row: 0, col: 1});
    const navigated = getWorkbookCellReadModels(session.snapshot(), bounds);
    expect(navigated[0].cell).toBe(before[0].cell);
    expect(navigated[0].display).toBe(before[0].display);
    expect(navigated[0].isActive).toBe(false);
    expect(navigated[1].isActive).toBe(true);
    session.beginEdit();
    expect(getWorkbookCellReadModels(session.snapshot(), bounds)[1].isEditing).toBe(true);
    session.cancelEdit();
    await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "updated"}]});
    expect(getWorkbookCellReadModels(session.snapshot(), bounds)[0].display.text).toBe("updated");
    expect(before[0].display.text).toBe("first");
  } finally {session.dispose();}
});
