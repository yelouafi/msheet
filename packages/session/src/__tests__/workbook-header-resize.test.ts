import {expect, it} from "vitest";
import {createWorkbookSession} from "../workbook-session";
import {getWorkbookHeaderResizeReadModel} from "../workbook-header-resize";

it("normalizes and unions whole-axis bands without including partial selections", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  await session.selectHeader("sheet-1", {kind: "column", index: 3});
  await session.selectHeader("sheet-1", {kind: "column", index: 1}, true);
  await session.selectHeader("sheet-1", {kind: "column", index: 2}, false, true);
  await session.selectHeader("sheet-1", {kind: "column", index: 4}, true);
  await session.selectHeader("sheet-1", {kind: "column", index: 7}, false, true);
  await session.selectHeader("sheet-1", {kind: "row", index: 8}, false, true);
  await session.selectHeader("sheet-1", {kind: "row", index: 6}, true);
  await session.selectCell("sheet-1", {row: 10, col: 1}, false, true);
  await session.selectCell("sheet-1", {row: 12, col: 2}, true);
  expect(getWorkbookHeaderResizeReadModel(session.snapshot())).toEqual({
    row: [{start: 6, end: 8}], column: [{start: 1, end: 4}, {start: 7, end: 7}],
  });
  session.dispose();
});

it("auto-fits selected headers with one undoable measurement command", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  await session.selectHeader("sheet-1", {kind: "column", index: 1});
  await session.selectHeader("sheet-1", {kind: "column", index: 3}, false, true);
  const result = await session.autoFitHeader("column", 3, async ({bands}) => {
    expect(bands).toEqual([{start: 1, end: 1}, {start: 3, end: 3}]);
    return [{index: 1, size: 45}, {index: 3, size: 90}];
  });
  expect(result.status).toBe("committed"); expect(session.snapshot().history.undoDepth).toBe(1);
  await session.undo(); expect(session.snapshot().workbook.sheet("sheet-1").columnWidths).toEqual({});
  await session.redo(); expect(session.snapshot().workbook.sheet("sheet-1").columnWidths).toEqual({1: 45, 3: 90});
  session.dispose();
});

it("discards auto-fit measurements after navigation, workbook mutation, editing or disposal", async () => {
  for (const reason of ["navigation", "workbook", "editing", "dispose"] as const) {
    const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
    let finish!: () => void;
    const pending = session.autoFitHeader("column", 0, async ({isCanceled}) => {
      await new Promise<void>(resolve => {finish = resolve;});
      expect(isCanceled()).toBe(true); return [{index: 0, size: 40}];
    });
    if (reason === "navigation") session.selectCell("sheet-1", {row: 1, col: 1});
    if (reason === "workbook") await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "changed"}]});
    if (reason === "editing") session.beginEdit("draft");
    if (reason === "dispose") session.dispose();
    finish(); expect((await pending).status).toBe("unchanged");
    expect(session.snapshot().workbook.sheet("sheet-1").columnWidths).toEqual({});
    session.dispose();
  }
});

it("rejects measurements outside the captured targets and invalid sizes", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  for (const writes of [[{index: 2, size: 50}], [{index: 0, size: NaN}], [{index: 0, size: 0}], [{index: 0, size: 40}, {index: 0, size: 50}]])
    await expect(session.autoFitHeader("column", 0, async () => writes)).rejects.toThrow("Invalid auto-fit measurement");
  expect(session.snapshot().history.undoDepth).toBe(0); session.dispose();
});

it("lets cancellation or a newer auto-fit request supersede unfinished measurements", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  for (const newer of [false, true]) {
    let finish!: () => void;
    const pending = session.autoFitHeader("column", 0, async () => {
      await new Promise<void>(resolve => {finish = resolve;}); return [{index: 0, size: 50}];
    });
    if (newer) await session.autoFitHeader("column", 0, async () => [{index: 0, size: 80}]);
    else session.cancelHeaderAutoFit();
    finish(); expect((await pending).status).toBe("unchanged");
    expect(session.snapshot().workbook.sheet("sheet-1").columnWidths[0]).toBe(newer ? 80 : undefined);
  }
  session.dispose();
});

it("gives measurement hosts immutable targets even for an unselected header", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  await session.autoFitHeader("column", 2, async ({bands}) => {
    expect(Object.isFrozen(bands)).toBe(true); expect(Object.isFrozen(bands[0])).toBe(true);
    expect(bands).toEqual([{start: 2, end: 2}]); return [{index: 2, size: 40}];
  });
  expect(session.snapshot().workbook.sheet("sheet-1").columnWidths).toEqual({2: 40}); session.dispose();
});
