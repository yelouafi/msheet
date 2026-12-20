import {expect, it} from "vitest";
import {createWorkbookSession, loadWorkbookSession, getWorkbookPrintReadModel} from "@msheet/session";
import {createWorkbookGridWindowInput} from "../workbook-grid-window";
import {buildWorkbookCanvasCells} from "../workbook-canvas-cell-source";
import {getCanvasCellPaintedTextLayout, getCanvasOverflowHiddenGridBoundaries} from "../sheet-canvas-cell-paint";
import {createSheetCanvasPaintCaches} from "../sheet-canvas";
import {createSpreadsheetPrintPreviewViewModel} from "../print-preview-view-model";
import {getDisplayLines} from "../sheet-canvas-text";
import {CanvasRasterFake} from "./canvas-raster-fake";

const sheetId = "sheet-1";
const word = "iiiiiiiiiiiiiiiiiiii";
const settings = {orientation: "portrait", paperSize: {kind: "preset", id: "a4"},
  margins: {kind: "custom", topMm: 0, leftMm: 0, bottomMm: 0, rightMm: 0},
  scaling: {kind: "actual"}, printGridlines: true, printHeadings: false} as const;
const grid = (session: ReturnType<typeof createWorkbookSession>, rows = 1, cols = 1) => {
  const snapshot = session.snapshot(), {layout} = createWorkbookGridWindowInput(snapshot);
  const cells = buildWorkbookCanvasCells(snapshot, layout, {rowStart: 0, rowEnd: rows - 1, colStart: 0, colEnd: cols - 1});
  return {layout, cells};
};

for (const rich of [false, true]) it.each([
  {name: "authored right", align: "right", input: word, side: "right", anchor: 72, lines: ["iiiiiiii", "iiiiiiii", "iiii"], boxLeft: 0, boxWidth: 76},
  {name: "centre", align: "center", input: word, side: null, anchor: 50, lines: ["iiiiiiiiiii", "iiiiiiiii"], boxLeft: 0, boxWidth: 100},
  {name: "General number", align: undefined, input: "9", side: null, anchor: 96, lines: ["iiiiiiiiiii", "iiiiiiiii"], boxLeft: 0, boxWidth: 100},
  {name: "left", align: "left", input: word, side: "left", anchor: 28, lines: ["iiiiiiii", "iiiiiiii", "iiii"], boxLeft: 24, boxWidth: 76},
] as const)(`keeps ${rich ? "rich" : "plain"} $name indent box, placement and wrap width equal in grid and print at both scales`, async ({align, input, side, anchor, lines, boxLeft, boxWidth}) => {
  let session = createWorkbookSession({rows: 1, cols: 1}, error => {throw error;});
  try {
    expect((await session.execute({kind: "workbook.batch", commands: [
      {kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input}]},
      {kind: "cells.format", sheetId, writes: [{row: 0, col: 0, format: {align, indent: 2, fontSize: 12, wrapStyle: "wrap", displayFormat: input === "9" ? '"iiiiiiiiiiiiiiiiiiii"' : undefined}}]},
      {kind: "sheet.setDimensions", sheetId, axis: "row", writes: [{index: 0, size: 96}]},
      {kind: "sheet.setPrintSettings", sheetId, settings},
    ]})).status).toBe("committed");
    if (rich && input === word) {
      const document = JSON.parse(JSON.stringify(session.snapshot().workbook.document()));
      document.sheets[sheetId].cells[0].data.content.runs = [{text: word, font: {italic: true}}];
      session.dispose();
      const loaded = loadWorkbookSession(document, {resultAgreement: "strict"}, error => {throw error;});
      if (loaded.status !== "loaded") throw Error(loaded.message);
      session = loaded.session;
    }
    const {cells} = grid(session); expect(cells).toHaveLength(1);
    expect(cells[0].textRuns?.length ?? 0).toBe(rich && input === word ? 1 : 0);
    expect(cells[0]).toMatchObject({indentSide: side, indentLevel: 2});
    const painted = getCanvasCellPaintedTextLayout(new CanvasRasterFake(), createSheetCanvasPaintCaches(), cells[0]);
    expect(painted.lines.map(line => line.text)).toEqual(lines);
    expect(painted.lines.map(line => line.anchorX)).toEqual(lines.length === 3 ? [anchor, anchor, anchor] : [anchor, anchor]);
    for (const percentage of [100, 50]) {
      expect((await session.execute({kind: "sheet.setPrintSettings", sheetId, settings: {...settings, scaling: {kind: "percentage", percentage}}})).status).toBe("committed");
      const model = createSpreadsheetPrintPreviewViewModel(getWorkbookPrintReadModel(session.snapshot()),
        {measureTextWidthPx: (text, font) => text.length * 8 * font.sizePt / 9});
      expect(model.pages).toHaveLength(1); expect(model.pages[0].texts).toHaveLength(1);
      const text = model.pages[0].texts[0];
      const scale = percentage / 100, pxPerMm = 96 / 25.4;
      expect(text.textBoxLeftMm * pxPerMm / scale).toBeCloseTo(boxLeft, 8);
      expect(text.textBoxWidthMm * pxPerMm / scale).toBeCloseTo(boxWidth, 8);
      expect(text.paintTextAlign).toBe(align ?? "right");
      const ctx = new CanvasRasterFake(); ctx.font = `${12 * scale}px Arial`;
      const printLines = getDisplayLines(ctx, new Map(), ctx.font, text.text,
        (text.textBoxWidthMm - 2 * text.textPaddingMm) * pxPerMm, text.wrapStyle);
      expect(printLines).toEqual(lines);
      const printAnchor = text.paintTextAlign === "right" ? text.textBoxLeftMm + text.textBoxWidthMm - text.textPaddingMm
        : text.paintTextAlign === "left" ? text.textBoxLeftMm + text.textPaddingMm : text.textBoxLeftMm + text.textBoxWidthMm / 2;
      expect(printAnchor * pxPerMm / scale).toBeCloseTo(anchor, 8);
    }
  } finally {session.dispose();}
});

it("moves right-indented overflow left across the gridline and ends merged text at the merge right edge", async () => {
  const session = createWorkbookSession({rows: 2, cols: 4}, error => {throw error;});
  try {
    expect((await session.execute({kind: "workbook.batch", commands: [
      {kind: "cells.write", sheetId, writes: [{row: 0, col: 1, input: "iiiiiiiiii"}, {row: 1, col: 1, input: "iiii"}]},
      {kind: "cells.format", sheetId, writes: [0, 1].map(row => ({row, col: 1, format: {align: "right", indent: 2, fontSize: 12}}))},
      {kind: "cells.merge", sheetId, range: {start: {row: 1, col: 1}, end: {row: 1, col: 2}}, mode: "all", coveredContent: "reject"},
    ]})).status).toBe("committed");
    const {layout, cells} = grid(session, 2, 4); expect(cells).toHaveLength(7);
    const owners = cells.filter(cell => cell.displayValue); expect(owners).toHaveLength(2);
    const ctx = new CanvasRasterFake(), caches = createSheetCanvasPaintCaches();
    expect(owners.map(cell => getCanvasCellPaintedTextLayout(ctx, caches, cell).lines.map(line => [line.anchorX, line.unclippedLeft, line.right])))
      .toEqual([[[172, 92, 172]], [[272, 240, 272]]]);
    expect([...getCanvasOverflowHiddenGridBoundaries(ctx, caches, layout, cells)].map(([row, xs]) => [row, [...xs]]))
      .toEqual([[0, [100]]]);
  } finally {session.dispose();}
});

it("drops authored right indent for blocked numeric fallback in both grid and print", async () => {
  const session = createWorkbookSession({rows: 1, cols: 1}, error => {throw error;});
  try {
    expect((await session.execute({kind: "workbook.batch", commands: [
      {kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "123456789"}]},
      {kind: "cells.format", sheetId, writes: [{row: 0, col: 0, format: {align: "right", indent: 2, fontSize: 12}}]},
      {kind: "sheet.setPrintSettings", sheetId, settings},
    ]})).status).toBe("committed");
    const {cells} = grid(session); expect(cells).toHaveLength(1);
    const painted = getCanvasCellPaintedTextLayout(new CanvasRasterFake(), createSheetCanvasPaintCaches(), cells[0]);
    expect(painted.lines).toHaveLength(1);
    expect(painted.lines[0]).toMatchObject({textAlign: "left", anchorX: 4, left: 4, right: 76});
    const model = createSpreadsheetPrintPreviewViewModel(getWorkbookPrintReadModel(session.snapshot()), {measureTextWidthPx: text => text.length * 8});
    expect(model.pages).toHaveLength(1); expect(model.pages[0].texts).toHaveLength(1);
    const text = model.pages[0].texts[0];
    expect(text.paintTextAlign).toBe("left"); expect(text.textBoxLeftMm).toBe(0);
    expect(text.textBoxWidthMm).toBeCloseTo(26.458333, 6);
  } finally {session.dispose();}
});


it("uses left paint for merged numeric overflow in both grid and print", async () => {
  const session = createWorkbookSession({rows: 1, cols: 2}, error => {throw error;});
  try {
    expect((await session.execute({kind: "workbook.batch", commands: [
      {kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "9"}]},
      {kind: "cells.format", sheetId, writes: [{row: 0, col: 0, format: {align: "right", indent: 2,
        fontSize: 12, wrapStyle: "overflow", displayFormat: '\"iiiiiiiiiiiiiiiiiiiiii\"'}}]},
      {kind: "cells.merge", sheetId, range: {start: {row: 0, col: 0}, end: {row: 0, col: 1}}, mode: "all", coveredContent: "reject"},
      {kind: "sheet.setPrintSettings", sheetId, settings},
    ]})).status).toBe("committed");
    const {cells} = grid(session, 1, 2); expect(cells).toHaveLength(1);
    const painted = getCanvasCellPaintedTextLayout(new CanvasRasterFake(), createSheetCanvasPaintCaches(), cells[0]);
    expect(painted.lines).toHaveLength(1);
    expect(painted.lines[0]).toMatchObject({width: 176, textAlign: "left", anchorX: 4, left: 4, right: 180});
    const model = createSpreadsheetPrintPreviewViewModel(getWorkbookPrintReadModel(session.snapshot()), {measureTextWidthPx: text => text.length * 8});
    expect(model.pages).toHaveLength(1); expect(model.pages[0].cells).toHaveLength(1); expect(model.pages[0].texts).toHaveLength(0);
    const text = model.pages[0].cells[0].mergedText!;
    expect(text.paintTextAlign).toBe("left");
    expect(text.textBoxLeftMm).toBe(0);
    expect(text.textBoxWidthMm).toBeCloseTo(52.916667, 6);
    expect((text.textBoxLeftMm + text.textPaddingMm) * 96 / 25.4).toBeCloseTo(4, 6);
    expect(text.clipLeftMm).toBe(0); expect(text.clipWidthMm).toBeCloseTo(52.916667, 6);
  } finally {session.dispose();}
});
