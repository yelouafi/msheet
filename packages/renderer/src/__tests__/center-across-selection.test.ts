import {expect, it} from "vitest";
import {createWorkbookSession, getWorkbookPrintReadModel} from "@msheet/session";
import {createWorkbookGridWindowInput} from "../workbook-grid-window";
import {buildWorkbookCanvasCells} from "../workbook-canvas-cell-source";
import {getGridCellEditorTextAlign} from "../cell-editor-overlay-view-model";
import {createSpreadsheetPrintPreviewViewModel} from "../print-preview-view-model";

it("shows centre-across as plain centre in canvas, editor and print, within the owner's own cell", async () => {
  const session = createWorkbookSession({rows: 3, cols: 3}, error => {throw error;});
  try {
    await session.pasteText("Title");
    expect((await session.execute({kind: "cells.format", sheetId: "sheet-1", writes: [
      {row: 0, col: 0, format: {align: "centerAcrossSelection"}}, {row: 0, col: 1, format: {align: "centerAcrossSelection"}},
    ]})).status).toBe("committed");
    const snapshot = session.snapshot(), {layout} = createWorkbookGridWindowInput(snapshot);
    const canvas = buildWorkbookCanvasCells(snapshot, layout, {rowStart: 0, rowEnd: 0, colStart: 0, colEnd: 1});
    expect(canvas).toHaveLength(2);
    expect(canvas[0]).toMatchObject({displayValue: "Title", textAlign: "center", rect: {left: 0, top: 0, width: 100, height: 24}});
    expect(getGridCellEditorTextAlign({input: "Title", value: "Title", format: {align: "centerAcrossSelection"}})).toBe("center");
    const print = getWorkbookPrintReadModel(snapshot);
    expect(print.sheets).toHaveLength(1); expect(print.sheets[0].cells).toHaveLength(2);
    expect(print.sheets[0].cells[0]).toMatchObject({text: "Title", textAlign: "center", format: {align: "centerAcrossSelection"}});
    const preview = createSpreadsheetPrintPreviewViewModel(print);
    expect(preview.pages).toHaveLength(1); expect(preview.pages[0].cells).toHaveLength(2);
    expect(preview.pages[0].cells[0]).toMatchObject({text: "Title", textAlign: "center", widthMm: 26.458333333333332});
  } finally {session.dispose();}
});
