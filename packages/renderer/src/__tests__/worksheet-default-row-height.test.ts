import {expect, it} from "vitest";
import {MIN_ROW_HEIGHT} from "@msheet/core/spreadsheet-defaults";
import {createWorkbookSession, loadWorkbookSession, getWorkbookPrintReadModel, getWorkbookPageLayoutReadModel} from "@msheet/session/runtime";
import {createWorkbookRowHeightResolver} from "../workbook-row-height-resolver";
import {createWorkbookHeaderAutoFitResolver} from "../workbook-header-auto-fit";
import {createWorkbookGridWindowInput} from "../workbook-grid-window";
import {buildGridRenderTransaction} from "../transaction";
import {getGridCellAtPoint} from "../grid-hit-testing";
import {createSpreadsheetPrintPreviewViewModel} from "../print-preview-view-model";
import {createGridPageLayoutViewModel} from "../page-layout-view-model";

function setup(defaultRowHeight = 17) {
  const seed = createWorkbookSession({rows: 100, cols: 4}, error => {throw error;});
  const document = seed.snapshot().workbook.document(); seed.dispose();
  const loaded = loadWorkbookSession({...document, sheets: {...document.sheets,
    "sheet-1": {...document.sheets["sheet-1"], defaultRowHeight}}}, {}, error => {throw error;});
  expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
  return loaded.session;
}
const range = {start: {row: 0, col: 0}, end: {row: 0, col: 0}};

it("commits 14px text at the minimum sheet default with matching dimensions and reloadable provenance", async () => {
  const session = setup(MIN_ROW_HEIGHT);
  session.attachRowHeightResolver(createWorkbookRowHeightResolver({measureText: () => {throw Error("Single line");}, yieldExecution: async () => {}}));
  try {
    expect((await session.execute({kind: "workbook.batch", commands: [
      {kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "fourteen"}]},
      {kind: "cells.format", sheetId: "sheet-1", writes: [{row: 0, col: 0, format: {fontSize: 14}}]},
    ]})).status).toBe("committed");
    expect(session.snapshot().workbook.sheet("sheet-1").defaultRowHeight).toBe(4);
    expect(session.snapshot().workbook.sheet("sheet-1").rowHeights).toEqual({0: 6});
    const document = session.snapshot().workbook.document();
    expect(document.results.automaticRows).toEqual([{sheetId: "sheet-1", row: 0, baseSize: null, size: 6}]);
    const loaded = loadWorkbookSession(document, {}, error => {throw error;});
    expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
    try {
      expect(loaded.session.snapshot().workbook.document()).toEqual(document);
      expect(loaded.session.snapshot().workbook.sheet("sheet-1").rowHeights).toEqual({0: 6});
    } finally {loaded.session.dispose();}
  } finally {session.dispose();}
});

it("auto-fits wrapped headers from 37 to 17 when measured text shrinks from 44 to 24", async () => {
  const session = setup();
  const resolver = createWorkbookHeaderAutoFitResolver({
    measureText: model => ({width: 40, height: model.text.includes("\n") ? 44 : 24}), yieldExecution: async () => {},
  });
  try {
    expect((await session.execute({kind: "workbook.batch", commands: [
      {kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "hello\nworld"}]},
      {kind: "cells.format", sheetId: "sheet-1", writes: [{row: 0, col: 0, format: {wrapStyle: "wrap"}}]},
    ]})).status).toBe("committed");
    expect((await session.autoFitHeader("row", 0, resolver)).status).toBe("committed");
    expect(session.snapshot().workbook.sheet("sheet-1").rowHeights).toEqual({0: 37});
    expect(session.snapshot().workbook.document().results.automaticRows ?? []).toEqual([]);
    expect((await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "short"}]})).status).toBe("committed");
    expect((await session.autoFitHeader("row", 0, resolver)).status).toBe("committed");
    expect(session.snapshot().workbook.sheet("sheet-1").rowHeights).toEqual({0: 17});
    expect(session.snapshot().workbook.document().results.automaticRows ?? []).toEqual([]);
  } finally {session.dispose();}
});

it("refreshes imported small-font rows and auto-fits populated and empty headers to 17", async () => {
  const session = setup();
  try {
    expect((await session.execute({kind: "workbook.batch", commands: [
      {kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "nine"}, {row: 1, col: 0, input: "ten"}]},
      {kind: "cells.format", sheetId: "sheet-1", writes: [{row: 0, col: 0, format: {fontSize: 9}}, {row: 1, col: 0, format: {fontSize: 10}}]},
    ]})).status).toBe("committed");
    // Reopen the native document before attaching the real renderer resolver.
    const loaded = loadWorkbookSession(session.snapshot().workbook.document(), {}, error => {throw error;});
    expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
    const reopened = loaded.session;
    try {
      reopened.attachRowHeightResolver(createWorkbookRowHeightResolver({measureText: () => {throw Error("Single line");}, yieldExecution: async () => {}}));
      await reopened.refreshRowHeights();
      expect(reopened.snapshot().workbook.sheet("sheet-1").rowHeights).toEqual({});
      expect(reopened.snapshot().workbook.document().results.automaticRows ?? []).toEqual([]);
      const resolver = createWorkbookHeaderAutoFitResolver({measureText: model => ({width: 40, height: parseFloat(model.style.lineHeight) + 4}), yieldExecution: async () => {}});
      for (const row of [0, 1, 2]) expect((await reopened.autoFitHeader("row", row, resolver)).status).toBe("committed");
      expect(reopened.snapshot().workbook.sheet("sheet-1").rowHeights).toEqual({0: 17, 1: 17, 2: 17});
    } finally {reopened.dispose();}
  } finally {session.dispose();}
});

it("grows 24px text to 34 and two wrapped lines to 37, then restores defaults and exact history", async () => {
  const session = setup();
  session.attachRowHeightResolver(createWorkbookRowHeightResolver({measureText: model => ({height: model.text.includes("\n") ? 44 : 24}), yieldExecution: async () => {}}));
  try {
    expect((await session.execute({kind: "workbook.batch", commands: [
      {kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "large"}, {row: 1, col: 0, input: "hello\nworld"}]},
      {kind: "cells.format", sheetId: "sheet-1", writes: [{row: 0, col: 0, format: {fontSize: 24}}, {row: 1, col: 0, format: {wrapStyle: "wrap"}}]},
    ]})).status).toBe("committed");
    expect(session.snapshot().workbook.sheet("sheet-1").rowHeights).toEqual({0: 34, 1: 37});
    expect(session.snapshot().workbook.document().results.automaticRows).toEqual([
      {sheetId: "sheet-1", row: 0, baseSize: null, size: 34}, {sheetId: "sheet-1", row: 1, baseSize: null, size: 37},
    ]);
    const expanded = session.snapshot().workbook.document();
    expect((await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 0, input: "short"}]})).status).toBe("committed");
    expect(session.snapshot().workbook.sheet("sheet-1").rowHeights).toEqual({0: 34});
    const shortened = session.snapshot().workbook.document();
    await session.undo(); expect(session.snapshot().workbook.document()).toEqual(expanded);
    await session.redo(); expect(session.snapshot().workbook.document()).toEqual(shortened);
    expect((await session.execute({kind: "cells.clearAll", sheetId: "sheet-1", ranges: [range, {start: {row: 1, col: 0}, end: {row: 1, col: 0}}]})).status).toBe("committed");
    expect(session.snapshot().workbook.sheet("sheet-1").rowHeights).toEqual({});
    expect(session.snapshot().workbook.document().results.automaticRows ?? []).toEqual([]);
    const cleared = session.snapshot().workbook.document();
    await session.undo(); expect(session.snapshot().workbook.document()).toEqual(shortened);
    await session.redo(); expect(session.snapshot().workbook.document()).toEqual(cleared);
  } finally {session.dispose();}
});

it("retains expansion below 24 and auto-fits relative to the standard font", async () => {
  const session = setup();
  session.attachRowHeightResolver(createWorkbookRowHeightResolver({measureText: () => ({height: 44}), yieldExecution: async () => {}}));
  try {
    expect((await session.execute({kind: "workbook.batch", commands: [
      {kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "fifteen"}]},
      {kind: "cells.format", sheetId: "sheet-1", writes: [{row: 0, col: 0, format: {fontSize: 15}}]},
    ]})).status).toBe("committed");
    expect(session.snapshot().workbook.sheet("sheet-1").rowHeights).toEqual({0: 20});
    expect(session.snapshot().workbook.document().results.automaticRows).toEqual([{sheetId: "sheet-1", row: 0, baseSize: null, size: 20}]);
    expect((await session.execute({kind: "cells.format", sheetId: "sheet-1", writes: [{row: 0, col: 0, format: {fontSize: 24}}]})).status).toBe("committed");
    const resolver = createWorkbookHeaderAutoFitResolver({measureText: () => ({width: 40, height: 41}), yieldExecution: async () => {}});
    expect((await session.autoFitHeader("row", 0, resolver)).status).toBe("committed");
    expect(session.snapshot().workbook.sheet("sheet-1").rowHeights).toEqual({0: 34});
    expect(session.snapshot().workbook.document().results.automaticRows ?? []).toEqual([]);
  } finally {session.dispose();}
});

it("uses 17px offsets after insertion and reset, 34px at zoom two, and frozen-pane hit testing", async () => {
  const session = setup();
  try {
    expect((await session.execute({kind: "sheet.spliceAxis", sheetId: "sheet-1", axis: "row", operation: "insert", index: 0, count: 3})).status).toBe("committed");
    expect((await session.execute({kind: "sheet.setDimensions", sheetId: "sheet-1", axis: "row", writes: [{index: 1, size: 40}]})).status).toBe("committed");
    expect((await session.execute({kind: "sheet.setDimensions", sheetId: "sheet-1", axis: "row", writes: [{index: 1, size: null}]})).status).toBe("committed");
    expect((await session.execute({kind: "sheet.setFreeze", sheetId: "sheet-1", rows: 2, cols: 0})).status).toBe("committed");
    const snapshot = session.snapshot(), input = createWorkbookGridWindowInput(snapshot);
    expect(input.layout.rowBoundaries).toHaveLength(104);
    expect(input.layout.rowBoundaries.slice(0, 5)).toEqual([0, 17, 34, 51, 68]);
    expect(input.freeze).toEqual({frozenRows: 2, frozenColumns: 0, width: 0, height: 34});
    const transaction = buildGridRenderTransaction({...input, viewport: {width: 800, height: 400, scrollTop: 0, scrollLeft: 0}});
    for (const [y, row] of [[1, 0], [18, 1], [35, 2], [52, 3]]) {
      expect(getGridCellAtPoint({layout: input.layout, renderTransaction: transaction,
        point: {x: input.chrome.rowHeaderWidth + 1, y: input.chrome.columnHeaderHeight + y}})).toEqual({row, col: 0});
    }
    await session.execute({kind: "sheet.setZoom", sheetId: "sheet-1", zoom: 200});
    expect(createWorkbookGridWindowInput(session.snapshot()).layout.rowBoundaries.slice(0, 5)).toEqual([0, 34, 68, 102, 136]);
  } finally {session.dispose();}
});

it("passes 17px default rows through session print models into exact preview and page-layout breaks", async () => {
  const session = setup();
  try {
    expect((await session.execute({kind: "sheet.setPrintSettings", sheetId: "sheet-1", settings: {
      orientation: "portrait", scaling: {kind: "actual"}, printGridlines: false,
      paperSize: {kind: "custom", widthMm: 100, heightMm: 100}, margins: {kind: "custom", topMm: 0, bottomMm: 0, leftMm: 0, rightMm: 0},
      printArea: [{start: {row: 0, col: 0}, end: {row: 99, col: 0}}], printHeadings: false,
    }})).status).toBe("committed");
    const snapshot = session.snapshot(), print = getWorkbookPrintReadModel(snapshot), page = getWorkbookPageLayoutReadModel(snapshot);
    expect(print.sheets).toHaveLength(1); expect(print.sheets[0].defaultRowHeight).toBe(17); expect(page.defaultRowHeight).toBe(17);
    const preview = createSpreadsheetPrintPreviewViewModel(print, {measureTextWidthPx: (text, font) => text.length * font.sizePt});
    expect(preview.pages).toHaveLength(5);
    expect(preview.pages.map(p => p.rows.map(r => r.index))).toEqual([
      [0, 1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 17, 18, 19, 20, 21],
      [22, 23, 24, 25, 26, 27, 28, 29, 30, 31, 32, 33, 34, 35, 36, 37, 38, 39, 40, 41, 42, 43],
      [44, 45, 46, 47, 48, 49, 50, 51, 52, 53, 54, 55, 56, 57, 58, 59, 60, 61, 62, 63, 64, 65],
      [66, 67, 68, 69, 70, 71, 72, 73, 74, 75, 76, 77, 78, 79, 80, 81, 82, 83, 84, 85, 86, 87],
      [88, 89, 90, 91, 92, 93, 94, 95, 96, 97, 98, 99],
    ]);
    const layout = createGridPageLayoutViewModel({layout: createWorkbookGridWindowInput(snapshot).layout, mode: "page-layout", sheet: page});
    expect(layout.pageCount).toBe(5);
    expect(layout.breaks).toEqual([
      {axis: "row", index: 22, kind: "automatic", position: 374, printAreaIndex: 0},
      {axis: "row", index: 44, kind: "automatic", position: 748, printAreaIndex: 0},
      {axis: "row", index: 66, kind: "automatic", position: 1122, printAreaIndex: 0},
      {axis: "row", index: 88, kind: "automatic", position: 1496, printAreaIndex: 0},
    ]);
  } finally {session.dispose();}
});

it("uses sheet defaults for repeat titles and minimum page capacity", async () => {
  const session = setup();
  try {
    expect((await session.execute({kind: "sheet.setDimensions", sheetId: "sheet-1", axis: "row",
      writes: [{index: 5, size: 10}, {index: 6, size: 10}, {index: 7, size: 10}, {index: 8, size: 10}]})).status).toBe("committed");
    expect((await session.execute({kind: "sheet.setPrintSettings", sheetId: "sheet-1", settings: {
      orientation: "portrait", scaling: {kind: "actual"}, printGridlines: false, printHeadings: false,
      paperSize: {kind: "custom", widthMm: 25, heightMm: 25},
      margins: {kind: "custom", topMm: 0, bottomMm: 0, leftMm: 0, rightMm: 0},
      printArea: [{start: {row: 5, col: 0}, end: {row: 8, col: 0}}], repeatRows: {start: 0, end: 4},
    }})).status).toBe("committed");
    const snapshot = session.snapshot(), preview = createSpreadsheetPrintPreviewViewModel(getWorkbookPrintReadModel(snapshot), {measureTextWidthPx: (text, font) => text.length * font.sizePt});
    expect(preview.pages.map(page => page.rows.map(row => row.index))).toEqual([
      [0, 1, 2, 3, 4, 5], [0, 1, 2, 3, 4, 6], [0, 1, 2, 3, 4, 7], [0, 1, 2, 3, 4, 8],
    ]);
    expect(preview.pages[0].rows[0].heightMm).toBeCloseTo(4.4979166667, 9);
    expect(preview.pages[0].rows[5].heightMm).toBeCloseTo(2.6458333333, 9);
    const page = createGridPageLayoutViewModel({layout: createWorkbookGridWindowInput(snapshot).layout,
      mode: "page-layout", sheet: getWorkbookPageLayoutReadModel(snapshot)});
    expect(page.pageCount).toBe(4);
    expect(page.breaks).toEqual([
      {axis: "row", index: 6, kind: "automatic", position: 95, printAreaIndex: 0},
      {axis: "row", index: 7, kind: "automatic", position: 105, printAreaIndex: 0},
      {axis: "row", index: 8, kind: "automatic", position: 115, printAreaIndex: 0},
    ]);
  } finally {session.dispose();}
});

it("paginates 50mm pages with 17px repeat rows 0–4 and content rows 5–24", async () => {
  const session = setup();
  try {
    expect((await session.execute({kind: "sheet.setPrintSettings", sheetId: "sheet-1", settings: {
      orientation: "portrait", scaling: {kind: "actual"}, printGridlines: false, printHeadings: false,
      paperSize: {kind: "custom", widthMm: 50, heightMm: 50},
      margins: {kind: "custom", topMm: 0, bottomMm: 0, leftMm: 0, rightMm: 0},
      printArea: [{start: {row: 5, col: 0}, end: {row: 24, col: 0}}], repeatRows: {start: 0, end: 4},
    }})).status).toBe("committed");
    const snapshot = session.snapshot();
    const page = createGridPageLayoutViewModel({layout: createWorkbookGridWindowInput(snapshot).layout,
      mode: "page-layout", sheet: getWorkbookPageLayoutReadModel(snapshot)});
    expect(page.pageCount).toBe(4);
    expect(page.pages).toHaveLength(4);
    expect(page.pages.map(item => item.sourceBounds)).toEqual([
      {topLeft: {row: 5, col: 0}, bottomRight: {row: 10, col: 0}},
      {topLeft: {row: 11, col: 0}, bottomRight: {row: 16, col: 0}},
      {topLeft: {row: 17, col: 0}, bottomRight: {row: 22, col: 0}},
      {topLeft: {row: 23, col: 0}, bottomRight: {row: 24, col: 0}},
    ]);
    expect(page.breaks).toEqual([
      {axis: "row", index: 11, kind: "automatic", position: 187, printAreaIndex: 0},
      {axis: "row", index: 17, kind: "automatic", position: 289, printAreaIndex: 0},
      {axis: "row", index: 23, kind: "automatic", position: 391, printAreaIndex: 0},
    ]);
  } finally {session.dispose();}
});
