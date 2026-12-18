import {expect, it, vi} from "vitest";
import {createWorkbookSession} from "@msheet/session";
import {hitTestGridHeader} from "../header-hit-testing";
import {createWorkbookGridFrame} from "../workbook-grid-frame";
import {createWorkbookHeaderResize, getWorkbookHeaderResizeCursor} from "../workbook-header-resize";

const viewport = {width: 600, height: 300, scrollLeft: 0, scrollTop: 0}, sheetId = "sheet-1";

it("derives resize cursors from the same frozen and zoomed hits used to begin dragging", async () => {
  const session = createWorkbookSession({rows: 100, cols: 30}, () => {}), resize = createWorkbookHeaderResize(() => {});
  await session.execute({kind: "sheet.setFreeze", sheetId, rows: 1, cols: 1});
  await session.execute({kind: "sheet.setZoom", sheetId, zoom: 200});
  const before = session.snapshot();
  const frame = createWorkbookGridFrame(before, {...viewport, scrollLeft: 200, scrollTop: 240});
  for (const [point, cursor] of [[{x: 299, y: 10}, "col-resize"], [{x: 20, y: 95}, "row-resize"],
    [{x: 20, y: 10}, undefined], [{x: 595, y: 10}, undefined], [{x: 250, y: 150}, undefined]] as const) {
    expect(getWorkbookHeaderResizeCursor(frame, point)).toBe(cursor);
    expect(resize.begin(frame, 1, point)).toBe(cursor !== undefined); resize.cancel();
  }
  expect(getWorkbookHeaderResizeCursor(frame, null)).toBeUndefined();
  expect(session.snapshot()).toBe(before);
  session.beginEdit("draft");
  expect(getWorkbookHeaderResizeCursor(createWorkbookGridFrame(session.snapshot(), viewport), {x: 150, y: 10})).toBeUndefined();
  session.dispose();
});

it("previews a column resize without writes and emits one undoable dimension command", async () => {
  const session = createWorkbookSession({rows: 100, cols: 30}, () => {}), resize = createWorkbookHeaderResize(() => {});
  const before = session.snapshot(), frame = createWorkbookGridFrame(before, viewport);
  expect(resize.begin(frame, 1, {x: 150, y: 10})).toBe(true);
  const initial = resize.snapshot();
  expect(resize.move(frame, 2, {x: 200, y: 10})).toBe(false);
  expect(resize.move(frame, 1, {x: 200, y: 10})).toBe(true);
  expect(resize.snapshot()).toMatchObject({size: 150, cursor: "col-resize", line: {left: 200}});
  expect(initial?.size).toBe(100);
  expect(session.snapshot()).toBe(before);
  expect(resize.end(frame, 2)).toBeNull();
  const command = resize.end(frame, 1)!;
  expect(command).toEqual({kind: "sheet.setDimensions", sheetId, axis: "column", writes: [{index: 0, size: 150}]});
  expect(resize.end(frame, 1)).toBeNull();
  expect((await session.execute(command)).status).toBe("committed");
  expect(session.snapshot().workbook.sheet(sheetId).columnWidths[0]).toBe(150);
  expect(session.snapshot().history.undoDepth).toBe(1);
  await session.undo();
  expect(createWorkbookGridFrame(session.snapshot(), viewport).frame.layout.columnBoundaries[1]).toBe(100);
  session.dispose();
});

it("converts frozen header movement from zoomed pixels and clamps shrinking to a positive size", async () => {
  const session = createWorkbookSession({rows: 100, cols: 30}, () => {}), resize = createWorkbookHeaderResize(() => {});
  await session.execute({kind: "sheet.setFreeze", sheetId, rows: 1, cols: 1});
  await session.execute({kind: "sheet.setZoom", sheetId, zoom: 200});
  const frame = createWorkbookGridFrame(session.snapshot(), {...viewport, scrollLeft: 200, scrollTop: 240});
  const top = frame.frame.renderTransaction.sheetSurfaceRect.top;
  expect(resize.begin(frame, 3, {x: 20, y: top + 48 - 1})).toBe(true);
  resize.move(frame, 3, {x: 20, y: top + 48 + 19});
  expect(resize.snapshot()).toMatchObject({size: 34, line: {top: top + 68}});
  expect(resize.end(frame, 3)).toMatchObject({axis: "row", writes: [{index: 0, size: 34}]});
  expect(resize.begin(frame, 4, {x: 299, y: 10})).toBe(true);
  resize.move(frame, 4, {x: -1000, y: 10});
  expect(resize.end(frame, 4)).toMatchObject({axis: "column", writes: [{index: 0, size: 30}]});
  session.dispose();
});

it("cancels stale geometry and editing, ignores invalid hits, and preserves fractional sizes on a click", async () => {
  const session = createWorkbookSession({rows: 100, cols: 30}, () => {}), errors = vi.fn(), resize = createWorkbookHeaderResize(errors);
  await session.execute({kind: "sheet.setDimensions", sheetId, axis: "column", writes: [{index: 0, size: 100.5}]});
  const frame = createWorkbookGridFrame(session.snapshot(), viewport);
  for (const point of [{x: 20, y: 10}, {x: 200, y: 80}, {x: NaN, y: 10}, {x: 595, y: 10}])
    expect(resize.begin(frame, 1, point)).toBe(false);
  resize.begin(frame, 1, {x: 150, y: 10});
  expect(resize.end(frame, 1)).toBeNull();
  const unsubscribe = resize.subscribe(() => {throw new Error("observer");});
  resize.begin(frame, 2, {x: 150, y: 10});
  resize.move(frame, 2, {x: 180, y: 10});
  resize.reconcile(createWorkbookGridFrame(session.snapshot(), {...viewport, scrollLeft: 50}));
  expect(resize.snapshot()).toBeNull(); expect(resize.end(frame, 2)).toBeNull();
  resize.begin(frame, 3, {x: 150, y: 10});
  session.beginEdit("draft");
  const editing = createWorkbookGridFrame(session.snapshot(), viewport);
  resize.reconcile(editing);
  expect(resize.snapshot()).toBeNull(); expect(resize.begin(editing, 3, {x: 150, y: 10})).toBe(false);
  expect(errors).toHaveBeenCalled(); unsubscribe(); session.dispose();
});

it("resizes disjoint selected columns once and restores all dimensions in one undo", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {}), resize = createWorkbookHeaderResize(() => {});
  await session.selectHeader(sheetId, {kind: "column", index: 1});
  await session.selectHeader(sheetId, {kind: "column", index: 3}, false, true);
  const frame = createWorkbookGridFrame(session.snapshot(), viewport);
  resize.begin(frame, 1, {x: 450, y: 10}); resize.move(frame, 1, {x: 470, y: 10});
  const command = resize.end(frame, 1)!;
  expect(command).toMatchObject({writes: [{index: 1, size: 120}, {index: 3, size: 120}]});
  await session.execute(command);
  expect(session.snapshot().workbook.sheet(sheetId).columnWidths).toEqual({1: 120, 3: 120});
  await session.undo();
  expect(session.snapshot().workbook.sheet(sheetId).columnWidths).toEqual({});
  await session.redo();
  expect(session.snapshot().workbook.sheet(sheetId).columnWidths).toEqual({1: 120, 3: 120});
  session.dispose();
});

it("resizes selected rows together but an unselected handle independently", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {}), resize = createWorkbookHeaderResize(() => {});
  await session.selectHeader(sheetId, {kind: "row", index: 3});
  await session.selectHeader(sheetId, {kind: "row", index: 1}, true);
  const frame = createWorkbookGridFrame(session.snapshot(), viewport);
  resize.begin(frame, 1, {x: 20, y: 120}); resize.move(frame, 1, {x: 20, y: 138});
  expect(resize.end(frame, 1)).toMatchObject({writes: [{index: 1, size: 42}, {index: 2, size: 42}, {index: 3, size: 42}]});
  resize.begin(frame, 2, {x: 20, y: 48}); resize.move(frame, 2, {x: 20, y: 66});
  expect(resize.end(frame, 2)).toMatchObject({writes: [{index: 0, size: 42}]});
  session.dispose();
});

it("cancels captured resize targets when selection or workbook changes", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {}), resize = createWorkbookHeaderResize(() => {});
  let frame = createWorkbookGridFrame(session.snapshot(), viewport);
  resize.begin(frame, 1, {x: 150, y: 10}); resize.move(frame, 1, {x: 180, y: 10});
  session.selectCell(sheetId, {row: 2, col: 2});
  frame = createWorkbookGridFrame(session.snapshot(), viewport);
  expect(resize.end(frame, 1)).toBeNull(); expect(resize.snapshot()).toBeNull();
  resize.begin(frame, 2, {x: 150, y: 10}); resize.move(frame, 2, {x: 180, y: 10});
  await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "changed"}]});
  expect(resize.end(createWorkbookGridFrame(session.snapshot(), viewport), 2)).toBeNull();
  session.dispose();
});

it("keeps the size badge inside the viewport while a resize leaves its bounds", () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {}), resize = createWorkbookHeaderResize(() => {});
  const frame = createWorkbookGridFrame(session.snapshot(), viewport);
  for (const [start, end, size] of [
    [{x: 150, y: 10}, {x: 2000, y: 10}, 1950],
    [{x: 20, y: 48}, {x: 20, y: 2000}, 1976],
  ] as const) {
    expect(resize.begin(frame, 1, start)).toBe(true); resize.move(frame, 1, end);
    const badge = resize.snapshot()!.badge;
    expect(badge.text).toBe(`${size}px`);
    expect(badge.left).toBeGreaterThanOrEqual(0); expect(badge.top).toBeGreaterThanOrEqual(0);
    expect(badge.left + badge.width).toBeLessThanOrEqual(viewport.width);
    expect(badge.top + badge.height).toBeLessThanOrEqual(viewport.height);
    resize.cancel(); expect(resize.snapshot()).toBeNull();
  }
  session.dispose();
});

it.each(["row", "column"] as const)("selects a %s centre at 10 percent and resizes the row or column above its boundary", async axis => {
  const session = createWorkbookSession({rows: 100, cols: 30}, () => {}), resize = createWorkbookHeaderResize(() => {});
  try {
    await session.execute({kind: "sheet.setZoom", sheetId, zoom: 10});
    if (axis === "column") await session.execute({kind: "sheet.setDimensions", sheetId, axis, writes: [{index: 0, size: 30}, {index: 1, size: 30}]});
    let frame = createWorkbookGridFrame(session.snapshot(), viewport);
    const centre = axis === "row" ? {x: 2, y: 6} : {x: 9.5, y: 1};
    expect(resize.begin(frame, 1, centre)).toBe(false);
    const hit = hitTestGridHeader({layout: frame.frame.layout, renderTransaction: frame.frame.renderTransaction, point: centre});
    expect(hit).toMatchObject(axis === "row" ? {kind: "row", row: 1, resizeRow: null} : {kind: "column", col: 1, resizeCol: null});
    await session.selectHeader(sheetId, {kind: axis, index: 1});
    expect(session.snapshot().selection.ranges).toEqual([axis === "row" ? {start: {row: 1, col: 0}, end: {row: 1, col: 29}, whole: "rows"} : {start: {row: 0, col: 1}, end: {row: 99, col: 1}, whole: "columns"}]);
    frame = createWorkbookGridFrame(session.snapshot(), viewport);
    const boundary = axis === "row" ? {x: 2, y: 7.2} : {x: 11, y: 1};
    expect(resize.begin(frame, 2, boundary)).toBe(true);
    resize.move(frame, 2, axis === "row" ? {x: 2, y: 9.6} : {x: 16, y: 1});
    const command = resize.end(frame, 2)!;
    expect(command).toEqual({kind: "sheet.setDimensions", sheetId, axis, writes: [{index: 1, size: axis === "row" ? 48 : 80}]});
    await session.execute(command);
    expect(axis === "row" ? session.snapshot().workbook.sheet(sheetId).rowHeights : session.snapshot().workbook.sheet(sheetId).columnWidths).toEqual(axis === "row" ? {1: 48} : {0: 30, 1: 80});
  } finally {session.dispose();}
});

it.each(["row", "column"] as const)("keeps a small %s selectable beside a larger predecessor at 10 percent", async axis => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {}), resize = createWorkbookHeaderResize(() => {});
  try {
    await session.execute({kind: "sheet.setZoom", sheetId, zoom: 10});
    await session.execute({kind: "sheet.setDimensions", sheetId, axis,
      writes: axis === "row" ? [{index: 0, size: 240}, {index: 1, size: 25}] : [{index: 0, size: 300}, {index: 1, size: 30}]});
    const frame = createWorkbookGridFrame(session.snapshot(), viewport);
    const centre = axis === "row" ? {x: 2, y: 27.65} : {x: 36.5, y: 1};
    expect(resize.begin(frame, 1, centre)).toBe(false);
    const hit = hitTestGridHeader({layout: frame.frame.layout, renderTransaction: frame.frame.renderTransaction, point: centre});
    expect(hit).toMatchObject(axis === "row" ? {kind: "row", row: 1, resizeRow: null} : {kind: "column", col: 1, resizeCol: null});
    const boundary = axis === "row" ? {x: 2, y: 28.9} : {x: 38, y: 1};
    expect(resize.begin(frame, 2, boundary)).toBe(true);
    resize.move(frame, 2, axis === "row" ? {x: 2, y: 31.4} : {x: 43, y: 1});
    const command = resize.end(frame, 2)!;
    expect(command).toEqual({kind: "sheet.setDimensions", sheetId, axis, writes: [{index: 1, size: axis === "row" ? 50 : 80}]});
    await session.execute(command);
    expect(axis === "row" ? session.snapshot().workbook.sheet(sheetId).rowHeights : session.snapshot().workbook.sheet(sheetId).columnWidths)
      .toEqual(axis === "row" ? {0: 240, 1: 50} : {0: 300, 1: 80});
  } finally {session.dispose();}
});
