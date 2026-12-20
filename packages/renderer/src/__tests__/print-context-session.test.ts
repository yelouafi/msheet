import {expect, it} from "vitest";
import {createWorkbookSession, getWorkbookPrintReadModel} from "@msheet/session";
import {createSpreadsheetPrintPreviewViewModel} from "../print-preview-view-model";
import {buildWorkbookCanvasCells} from "../workbook-canvas-cell-source";
import {createWorkbookGridWindowInput} from "../workbook-grid-window";
import {createSheetCanvasPaintCaches} from "../sheet-canvas";
import {getCanvasCellPaintedTextLayout} from "../sheet-canvas-cell-paint";
import {CanvasRasterFake} from "./canvas-raster-fake";

const sheetId = "sheet-1";
const settings = {orientation: "portrait", paperSize: {kind: "preset", id: "a4"},
  margins: {kind: "custom", topMm: 0, leftMm: 0, bottomMm: 0, rightMm: 0},
  scaling: {kind: "actual"}, printGridlines: true, printHeadings: false} as const;
const preview = (session: ReturnType<typeof createWorkbookSession>) => createSpreadsheetPrintPreviewViewModel(
  getWorkbookPrintReadModel(session.snapshot()), {measureTextWidthPx: text => text.length * 32});
const geometry = (page: ReturnType<typeof preview>["pages"][number]) => page.texts.map(text => [text.col, text.paintTextAlign,
  ...[text.textBoxLeftMm, text.clipLeftMm, text.clipWidthMm].map(value => Number(value.toFixed(6)))]);

it.each([
  {side: "left", owner: 0, headers: 1, start: 3, end: 5, align: "left" as const, box: -79.375},
  {side: "right", owner: 5, headers: 3, start: 0, end: 2, align: "right" as const, box: 132.291667},
])("paints an outside $side owner through hidden headers and suppresses its sheet boundaries", async ({owner, headers, start, end, align, box}) => {
  const session = createWorkbookSession({rows: 4, cols: 8}, () => {});
  try {
    expect((await session.execute({kind: "cells.write", sheetId, writes: [
      {row: 0, col: owner, input: "abcdefghijklmnopqrstuvwx"},
      {row: 0, col: headers, input: "Header1"}, {row: 0, col: headers + 1, input: "Header2"},
    ]})).status).toBe("committed");
    expect((await session.execute({kind: "cells.format", sheetId, writes: [{row: 0, col: owner, format: {align, fontSize: 16}}]})).status).toBe("committed");
    expect((await session.execute({kind: "table.create", sheetId, name: "Hidden", start: {row: 0, col: headers}, end: {row: 1, col: headers + 1}, hasHeaders: true})).status).toBe("committed");
    expect((await session.execute({kind: "table.setStyle", tableId: "table-1", options: {showHeaderRow: false}})).status).toBe("committed");
    expect((await session.execute({kind: "sheet.setPrintSettings", sheetId, settings: {...settings,
      printArea: [{start: {row: 0, col: start}, end: {row: 0, col: end}}]}})).status).toBe("committed");
    expect(getWorkbookPrintReadModel(session.snapshot()).sheets[0].contextCells.map(cell => cell.col)).toEqual([owner]);
    const model = preview(session);
    expect(model.pages).toHaveLength(1);
    expect(model.pages[0].cells).toEqual([]);
    expect(geometry(model.pages[0])).toEqual([[owner, align, box, 0, 79.375]]);
    expect(model.pages[0].gridlines.vertical.map(line => [line.key, Number(line.leftMm.toFixed(6))])).toEqual([["v:0:0", 0], ["v:3:0", 79.375]]);
  } finally {session.dispose();}
});

it("paints generated spill C1 into D:F and removes its text and suppression when the spill shrinks", async () => {
  const session = createWorkbookSession({rows: 4, cols: 8}, () => {});
  try {
    expect((await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 1, input: '={1,"abcdefghijklmnopqrstuvwx"}'}]})).status).toBe("committed");
    expect((await session.execute({kind: "sheet.setPrintSettings", sheetId, settings: {...settings,
      printArea: [{start: {row: 0, col: 3}, end: {row: 0, col: 5}}]}})).status).toBe("committed");
    const before = preview(session);
    expect(before.pages).toHaveLength(1);
    expect(geometry(before.pages[0])).toEqual([[2, "left", -26.458333, 0, 79.375]]);
    expect(before.pages[0].gridlines.vertical.map(line => line.key)).toEqual(["v:0:0", "v:3:0"]);
    expect((await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 1, input: "={1}"}]})).status).toBe("committed");
    const after = preview(session);
    expect(after.pages).toHaveLength(1);
    expect(after.pages[0].texts).toEqual([]);
    expect(after.pages[0].gridlines.vertical.map(line => line.key)).toEqual(["v:0:0", "v:1:0", "v:2:0", "v:3:0"]);
  } finally {session.dispose();}
});

it("retains the live numeric-only blocked-left fallback without expanding its clip in canvas or print", async () => {
  const session = createWorkbookSession({rows: 2, cols: 4}, () => {});
  try {
    expect((await session.execute({kind: "cells.write", sheetId, writes: [
      {row: 0, col: 0, input: "block"}, {row: 0, col: 1, input: "123456789012345"},
      {row: 1, col: 0, input: "block"}, {row: 1, col: 1, input: "123456789012345"},
    ]})).status).toBe("committed");
    expect((await session.execute({kind: "cells.format", sheetId, writes: [
      {row: 0, col: 1, format: {indent: 2}},
      {row: 1, col: 1, format: {displayFormat: "0.00", indent: 2}},
    ]})).status).toBe("committed");
    expect((await session.execute({kind: "sheet.setPrintSettings", sheetId, settings: {...settings,
      printArea: [{start: {row: 0, col: 0}, end: {row: 1, col: 3}}]}})).status).toBe("committed");
    const snapshot = session.snapshot(), {layout} = createWorkbookGridWindowInput(snapshot);
    const cells = buildWorkbookCanvasCells(snapshot, layout, {rowStart: 0, rowEnd: 1, colStart: 0, colEnd: 3});
    expect(cells).toHaveLength(8);
    const numbers = cells.filter(cell => cell.bounds.topLeft.col === 1);
    expect(numbers).toHaveLength(2);
    expect(numbers.map(cell => [cell.textAlign, cell.indentLevel])).toEqual([["right", 2], ["right", 2]]);
    expect(numbers.map(cell => cell.displayValue)).toEqual(["123456789012345", "123456789012345.00"]);
    const ctx = new CanvasRasterFake(), caches = createSheetCanvasPaintCaches();
    expect(numbers.map(cell => getCanvasCellPaintedTextLayout(ctx, caches, cell)).map(text => ({clip: text.clip, lines: text.lines.map(line => [line.textAlign, line.anchorX, line.left, line.right])}))).toEqual([
      {clip: {left: 100, top: 0, width: 100, height: 24}, lines: [["left", 104, 104, 200]]},
      {clip: {left: 100, top: 24, width: 100, height: 24}, lines: [["left", 104, 104, 200]]},
    ]);
    const model = preview(session);
    expect(model.pages).toHaveLength(1);
    expect(model.pages[0].texts).toHaveLength(4);
    expect(model.pages[0].texts.filter(text => text.col === 1).map(text => [text.text, text.paintTextAlign, Number(text.clipWidthMm.toFixed(6))])).toEqual([
      ["123456789012345", "left", 26.458333], ["123456789012345.00", "left", 26.458333],
    ]);
    expect(model.pages[0].gridlines.vertical.map(line => line.key)).toEqual(["v:0:0", "v:1:0", "v:2:0", "v:3:0", "v:4:0"]);
  } finally {session.dispose();}
});
