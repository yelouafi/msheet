import {expect, it} from "vitest";
import {createWorkbookSession, loadWorkbookSession, getWorkbookPrintReadModel} from "@msheet/session/runtime";
import {createWorkbookGridWindowInput} from "../workbook-grid-window";
import {buildWorkbookCanvasCells} from "../workbook-canvas-cell-source";
import {createSpreadsheetPrintPreviewViewModel} from "../print-preview-view-model";
import {createWorkbookRowHeightResolver} from "../workbook-row-height-resolver";
import {createWorkbookHeaderAutoFitResolver} from "../workbook-header-auto-fit";
const sheetId = "sheet-1";
function setup(showZeros: boolean) {
  const seed = createWorkbookSession({rows: 4, cols: 3}, () => {});
  const document = seed.snapshot().workbook.document(); seed.dispose();
  const loaded = loadWorkbookSession({...document, sheets: {...document.sheets,
    [sheetId]: {...document.sheets[sheetId], showZeros}}}, {}, error => {throw error;});
  expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
  return loaded.session;
}
it("keeps a hidden zero as a canvas and print overflow blocker", async () => {
  const session = setup(false);
  try {
    expect((await session.execute({kind: "cells.write", sheetId, writes: [
      {row: 0, col: 0, input: "Long heading overflowing into neighboring columns"}, {row: 0, col: 1, input: "0"},
    ]})).status).toBe("committed");
    const snapshot = session.snapshot(), {layout} = createWorkbookGridWindowInput(snapshot);
    const canvas = buildWorkbookCanvasCells(snapshot, layout, {rowStart: 0, rowEnd: 0, colStart: 0, colEnd: 2});
    expect(canvas).toHaveLength(3);
    expect(canvas[1].displayValue).toBe("");
    expect(canvas[0].textClipRect).toEqual({left: 0, width: 100});
    const print = getWorkbookPrintReadModel(snapshot);
    expect(print.sheets).toHaveLength(1); expect(print.sheets[0].cells).toHaveLength(2);
    expect(print.sheets[0].cells[1]).toMatchObject({text: "", hasContent: true});
    const preview = createSpreadsheetPrintPreviewViewModel(print, {measureTextWidthPx: (text, font) => text.length * font.sizePt});
    expect(preview.pages).toHaveLength(1); expect(preview.pages[0].cells).toHaveLength(2);
    expect(preview.pages[0].texts).toHaveLength(1);
    expect(preview.pages[0].texts[0]).toMatchObject({clipLeftMm: 17.78, clipWidthMm: 26.458333333333332});
  } finally {session.dispose();}
});
it.each([false, true])("sizes rows and auto-fits headers from displayed zero text with showZeros=%s", async showZeros => {
  const session = setup(showZeros);
  // Empty text contributes no dimensions; nonempty text has a deliberately tall/wide measurement.
  const host = {measureText: (model: {text: string}) => ({width: model.text ? 180 : 0, height: model.text ? 60 : 0}), yieldExecution: async () => {}};
  session.attachRowHeightResolver(createWorkbookRowHeightResolver(host));
  try {
    expect((await session.execute({kind: "workbook.batch", commands: [
      {kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "0"}, {row: 1, col: 0, input: "0"}]},
      {kind: "cells.format", sheetId, writes: [{row: 0, col: 0, format: {fontSize: 48, wrapStyle: "wrap"}},
        {row: 1, col: 0, format: {fontSize: 48}}]},
    ]})).status).toBe("committed");
    expect(session.snapshot().workbook.sheet(sheetId).rowHeights).toEqual(showZeros ? {0: 60, 1: 78} : {});
    const resolver = createWorkbookHeaderAutoFitResolver(host);
    expect((await session.autoFitHeader("column", 0, resolver)).status).toBe("committed");
    expect(session.snapshot().workbook.sheet(sheetId).columnWidths).toEqual(showZeros ? {0: 180} : {0: 100});
    expect((await session.autoFitHeader("row", 0, resolver)).status).toBe("committed");
    expect(session.snapshot().workbook.sheet(sheetId).rowHeights[0]).toBe(showZeros ? 60 : 24);
  } finally {session.dispose();}
});

it("isolates zero text in row-height and header auto-fit measurements across opposite sheets", async () => {
  const seed = setup(false);
  expect((await seed.createSheet("Visible zeros")).status).toBe("committed");
  const otherId = seed.snapshot().activeSheetId;
  const document = seed.snapshot().workbook.document(); seed.dispose();
  const loaded = loadWorkbookSession({...document, sheets: {...document.sheets,
    [otherId]: {...document.sheets[otherId], showZeros: true}}}, {}, error => {throw error;});
  expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
  const session = loaded.session;
  const host = {measureText: (model: {text: string}) => ({width: model.text === "0" ? 180 : 0, height: model.text === "0" ? 60 : 0}), yieldExecution: async () => {}};
  session.attachRowHeightResolver(createWorkbookRowHeightResolver(host));
  try {
    for (const id of [sheetId, otherId]) expect((await session.execute({kind: "workbook.batch", commands: [
      {kind: "cells.write", sheetId: id, writes: [{row: 0, col: 0, input: "0"}, {row: 1, col: 0, input: "0"}]},
      {kind: "cells.format", sheetId: id, writes: [{row: 0, col: 0, format: {fontSize: 48, wrapStyle: "wrap"}},
        {row: 1, col: 0, format: {fontSize: 48}}]},
    ]})).status).toBe("committed");
    expect(session.snapshot().workbook.sheets).toHaveLength(2);
    expect(session.snapshot().workbook.sheet(sheetId).rowHeights).toEqual({});
    expect(session.snapshot().workbook.sheet(otherId).rowHeights).toEqual({0: 60, 1: 78});
    const resolver = createWorkbookHeaderAutoFitResolver(host);
    // Fit the visible sheet first, then the hidden-zero sheet, using identical cells.
    for (const id of [otherId, sheetId]) {
      session.select(id, {activeCell: {row: 0, col: 0}, ranges: [{start: {row: 0, col: 0}, end: {row: 0, col: 0}}]});
      expect((await session.autoFitHeader("column", 0, resolver)).status).toBe("committed");
      expect((await session.autoFitHeader("row", 0, resolver)).status).toBe("committed");
    }
    expect(session.snapshot().workbook.sheet(sheetId).columnWidths).toEqual({0: 100});
    expect(session.snapshot().workbook.sheet(otherId).columnWidths).toEqual({0: 180});
    expect(session.snapshot().workbook.sheet(sheetId).rowHeights).toEqual({0: 24});
    expect(session.snapshot().workbook.sheet(otherId).rowHeights).toEqual({0: 60, 1: 78});
  } finally {session.dispose();}
});
