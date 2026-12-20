import {describe, expect, it} from "vitest";
import {createWorkbookSession, getWorkbookPrintReadModel} from "@msheet/session";
import {buildGridLayoutMetrics} from "@msheet/grid-layout";
import {buildWorkbookCanvasCells} from "../workbook-canvas-cell-source";
import {getCanvasCellPaintedTextLayout, getCanvasOverflowHiddenGridBoundaries} from "../sheet-canvas-cell-paint";
import {createSheetCanvasPaintCaches, paintSheetCanvas} from "../sheet-canvas";
import {createWorkbookGridFrame} from "../workbook-grid-frame";
import {createWorkbookGridWindowInput} from "../workbook-grid-window";
import {getGridCellEditorTextAlign} from "../cell-editor-overlay-view-model";
import {createSpreadsheetPrintPreviewViewModel} from "../print-preview-view-model";
import {createCenterAcrossSelectionRunResolver} from "../center-across-selection";
import {CanvasRasterFake} from "./canvas-raster-fake";

const sheetId = "sheet-1";
const window = {rowStart: 0, rowEnd: 10, colStart: 0, colEnd: 5};
const layout = buildGridLayoutMetrics({rows: 12, cols: 6, defaultColumnWidth: 100, defaultRowHeight: 24});

describe("canvas centre across selection", () => {
  it("matches Excel rows 1–11 with literal run anchors, clips and grid boundaries", async () => {
    const session = createWorkbookSession({rows: 12, cols: 6}, error => {throw error;});
    try {
      expect((await session.execute({kind: "cells.write", sheetId, writes: [
        {row: 0, col: 0, input: "Title"}, {row: 1, col: 1, input: "Title"},
        {row: 2, col: 0, input: "Title"}, {row: 2, col: 3, input: "x"},
        {row: 3, col: 0, input: "Title"}, {row: 4, col: 0, input: "'1234567890123456789012345678901234567890"},
        {row: 5, col: 0, input: "42"}, {row: 6, col: 0, input: "Over fills"},
        {row: 7, col: 1, input: "Title"}, {row: 8, col: 1, input: "Alone"},
        {row: 9, col: 0, input: "Title"}, {row: 9, col: 2, input: '=""'}, {row: 10, col: 2, input: "Title"},
      ]})).status).toBe("committed");
      const ends = [4, 4, 4, 2, 1, 2, 2, 2, 1, 4, 4];
      expect((await session.execute({kind: "cells.format", sheetId, writes: ends.flatMap((end, row) =>
        Array.from({length: end + 1}, (_, col) => ({row, col, format: {align: "centerAcrossSelection" as const,
          ...(row === 6 && col === 1 ? {bgColor: "#ffff00"} : {})}})))})).status).toBe("committed");
      const cells = buildWorkbookCanvasCells(session.snapshot(), layout, window);
      expect(cells).toHaveLength(66);
      const owners = cells.filter(cell => cell.displayValue !== "");
      expect(owners).toHaveLength(12);
      const ctx = new CanvasRasterFake(13), caches = createSheetCanvasPaintCaches();
      expect(owners.map(cell => getCanvasCellPaintedTextLayout(ctx, caches, cell).lines[0].anchorX))
        .toEqual([250, 300, 150, 400, 150, 100, 150, 150, 200, 150, 100, 350]);
      expect(owners.map(cell => cell.textClipRect)).toEqual([
        {left: 0, width: 600}, {left: 0, width: 600}, {left: 0, width: 300}, {left: 300, width: 300},
        {left: 0, width: 600}, {left: 0, width: 600}, {left: 0, width: 600}, {left: 0, width: 600},
        {left: 0, width: 600}, {left: 0, width: 600}, {left: 0, width: 200}, {left: 0, width: 600},
      ]);
      const hidden = getCanvasOverflowHiddenGridBoundaries(ctx, caches, layout, cells);
      expect(hidden.size).toBe(10);
      expect([...hidden].map(([row, xs]) => [row, [...xs]])).toEqual([
        [0, [100, 200, 300, 400]], [1, [200, 300, 400]], [2, [100, 200, 400]], [3, [100, 200]],
        [4, [100, 200]], [5, [100, 200]], [6, [100, 200]], [7, [200]], [9, [100]], [10, [300, 400]],
      ]);
      expect(cells[1].rect).toEqual({left: 100, top: 0, width: 100, height: 24});
      expect(cells[37].backgroundColor).toBe("#ffff00");
    } finally {session.dispose();}
  });
});

async function formatRun(session: ReturnType<typeof createWorkbookSession>, start = 0, end = 4, row = 0) {
  expect((await session.execute({kind: "cells.format", sheetId, writes: Array.from({length: end - start + 1}, (_, index) =>
    ({row, col: start + index, format: {align: "centerAcrossSelection" as const}}))})).status).toBe("committed");
}

it("stops wide D3 left overflow at owned follower C3, but permits unowned empty centre-across neighbours", async () => {
  const session = createWorkbookSession({rows: 12, cols: 6}, error => {throw error;});
  try {
    await formatRun(session);
    expect((await session.execute({kind: "cells.write", sheetId, writes: [
      {row: 0, col: 0, input: "Title"}, {row: 0, col: 3, input: "Wide text extending left across the other run"},
    ]})).status).toBe("committed");
    let cells = buildWorkbookCanvasCells(session.snapshot(), layout, {...window, rowEnd: 0});
    expect(cells).toHaveLength(6);
    expect(cells[3]).toMatchObject({textLayoutRect: {left: 300, width: 200}, textClipRect: {left: 300, width: 300}});
    expect((await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: ""}]})).status).toBe("committed");
    cells = buildWorkbookCanvasCells(session.snapshot(), layout, {...window, rowEnd: 0});
    expect(cells).toHaveLength(6);
    expect(cells[3].textClipRect).toEqual({left: 0, width: 600});
    expect((await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: '=""'}]})).status).toBe("committed");
    cells = buildWorkbookCanvasCells(session.snapshot(), layout, {...window, rowEnd: 0});
    expect(cells).toHaveLength(6);
    expect(cells[3].textClipRect).toEqual({left: 300, width: 300});
  } finally {session.dispose();}
});

it.each(["wrap", "clip", "merged", "dataBar", "iconSet"] as const)("lays out %s owners using the specified run or plain-centre rectangle", async kind => {
  const session = createWorkbookSession({rows: 12, cols: 6}, error => {throw error;});
  try {
    await formatRun(session);
    expect((await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: kind === "dataBar" || kind === "iconSet" ? "42" : "A wrapped heading"}]})).status).toBe("committed");
    if (kind === "merged") {
      expect((await session.execute({kind: "cells.merge", sheetId, range: {start: {row: 0, col: 0}, end: {row: 0, col: 1}}, mode: "all", coveredContent: "discard"})).status).toBe("committed");
    } else if (kind === "wrap" || kind === "clip") {
      expect((await session.execute({kind: "cells.format", sheetId, writes: [{row: 0, col: 0, format: {wrapStyle: kind}}]})).status).toBe("committed");
    } else {
      expect((await session.execute({kind: "conditionalFormat.create", sheetId, definition: {
        ranges: [{start: {row: 0, col: 0}, end: {row: 0, col: 0}}], format: {},
        condition: kind === "dataBar" ? {type: "dataBar", color: "#ff0000"} : {type: "iconSet", iconSet: "3Arrows", thresholds: [{type: "percent", value: 33}, {type: "percent", value: 67}]},
      }})).status).toBe("committed");
    }
    const cells = buildWorkbookCanvasCells(session.snapshot(), layout, {...window, rowEnd: 0});
    expect(cells).toHaveLength(kind === "merged" ? 5 : 6);
    const owner = cells[0], ctx = new CanvasRasterFake(13), caches = createSheetCanvasPaintCaches();
    expect(owner.rect.width).toBe(kind === "merged" ? 200 : 100);
    if (kind === "wrap") {
      expect(owner.textLayoutRect).toEqual({left: 0, top: 0, width: 500, height: 24});
      expect(owner.textClipRect).toEqual({left: 0, width: 500});
      expect(getCanvasCellPaintedTextLayout(ctx, caches, owner).lines.map(line => [line.text, line.anchorX])).toEqual([["A wrapped heading", 250]]);
      expect([...getCanvasOverflowHiddenGridBoundaries(ctx, caches, layout, cells).get(0)!]).toEqual([100, 200, 300, 400]);
    } else {
      expect(owner.textLayoutRect).toBeUndefined();
      expect(owner.centerAcrossRun).toBeUndefined();
      expect(getCanvasCellPaintedTextLayout(ctx, caches, owner).lines[0].anchorX).toBe(kind === "merged" ? 100 : kind === "iconSet" ? 60 : 50);
    }
  } finally {session.dispose();}
});

it("wraps text wider than the run within the run width, including vertically clipped lines", async () => {
  const session = createWorkbookSession({rows: 12, cols: 6}, error => {throw error;});
  try {
    await formatRun(session, 0, 1);
    expect((await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "'123456789012345678901234567890"}]})).status).toBe("committed");
    expect((await session.execute({kind: "cells.format", sheetId, writes: [{row: 0, col: 0, format: {wrapStyle: "wrap"}}]})).status).toBe("committed");
    const cells = buildWorkbookCanvasCells(session.snapshot(), layout, {...window, rowEnd: 0});
    expect(cells).toHaveLength(6);
    const ctx = new CanvasRasterFake(13), caches = createSheetCanvasPaintCaches();
    expect(getCanvasCellPaintedTextLayout(ctx, caches, cells[0]).lines.map(line => [line.text, line.anchorX]))
      .toEqual([["123456789012345678901234", 100], ["567890", 100]]);
    expect([...getCanvasOverflowHiddenGridBoundaries(ctx, caches, layout, cells).get(0)!]).toEqual([100]);
  } finally {session.dispose();}
});

it("restores run gridlines for an empty-formula owner and while its owner is edited", async () => {
  const session = createWorkbookSession({rows: 12, cols: 6}, error => {throw error;});
  try {
    await formatRun(session);
    const hidden = () => {
      const cells = buildWorkbookCanvasCells(session.snapshot(), layout, {...window, rowEnd: 0});
      expect(cells).toHaveLength(6);
      return [...getCanvasOverflowHiddenGridBoundaries(new CanvasRasterFake(13), createSheetCanvasPaintCaches(), layout, cells)];
    };
    expect((await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: '=""'}]})).status).toBe("committed");
    expect(hidden()).toEqual([]);
    expect((await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "Title"}]})).status).toBe("committed");
    expect(hidden().map(([row, xs]) => [row, [...xs]])).toEqual([[0, [100, 200, 300, 400]]]);
    session.beginEdit();
    expect(hidden()).toEqual([]);
    session.cancelEdit();
    expect(hidden().map(([row, xs]) => [row, [...xs]])).toEqual([[0, [100, 200, 300, 400]]]);
  } finally {session.dispose();}
});

it.each([false, true])("skips hidden-column content (%s) at two scroll positions", async content => {
  const session = createWorkbookSession({rows: 12, cols: 6}, error => {throw error;});
  try {
    await formatRun(session);
    expect((await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "Title"}, ...(content ? [{row: 0, col: 2, input: "x"}] : [])]})).status).toBe("committed");
    const hiddenLayout = {...layout, columnBoundaries: [0, 100, 200, 200, 300, 400, 500], width: 500};
    for (const colStart of [0, 3]) {
      const cells = buildWorkbookCanvasCells(session.snapshot(), hiddenLayout, {...window, rowEnd: 0, colStart});
      expect(cells).toHaveLength(colStart === 0 ? 5 : 4);
      const owners = cells.filter(cell => cell.displayValue !== "");
      expect(owners).toHaveLength(1);
      expect(owners[0]).toMatchObject({textLayoutRect: {left: 0, width: 400}});
      expect(getCanvasCellPaintedTextLayout(new CanvasRasterFake(13), createSheetCanvasPaintCaches(), owners[0]).lines[0].anchorX).toBe(200);
    }
  } finally {session.dispose();}
});

it("finds a run owner beyond overscan and truncates a long run identically at two scroll positions", async () => {
  const session = createWorkbookSession({rows: 1, cols: 400}, error => {throw error;});
  const wideLayout = buildGridLayoutMetrics({rows: 1, cols: 400, defaultColumnWidth: 100, defaultRowHeight: 24});
  try {
    await formatRun(session, 0, 399);
    expect((await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "Title"}]})).status).toBe("committed");
    for (const colStart of [4, 200]) {
      const cells = buildWorkbookCanvasCells(session.snapshot(), wideLayout, {rowStart: 0, rowEnd: 0, colStart, colEnd: colStart + 2});
      expect(cells).toHaveLength(4);
      const owners = cells.filter(cell => cell.displayValue !== "");
      expect(owners).toHaveLength(1);
      expect(owners[0]).toMatchObject({rect: {left: 0, width: 100}, textLayoutRect: {left: 0, width: 25600}, centerAcrossRun: {left: 0, width: 25600}});
      expect(getCanvasCellPaintedTextLayout(new CanvasRasterFake(13), createSheetCanvasPaintCaches(), owners[0]).lines[0].anchorX).toBe(12800);
    }
    const beyond = buildWorkbookCanvasCells(session.snapshot(), wideLayout, {rowStart: 0, rowEnd: 0, colStart: 260, colEnd: 262});
    expect(beyond).toHaveLength(3);
    expect(beyond.filter(cell => cell.displayValue !== "")).toHaveLength(0);
  } finally {session.dispose();}
});

it.each([0, 100])("keeps frozen runs sheet-level and paints only in the owner's pane at scroll %s", async scrollLeft => {
  const session = createWorkbookSession({rows: 2, cols: 12}, error => {throw error;});
  try {
    await formatRun(session);
    expect((await session.execute({kind: "workbook.batch", commands: [
      {kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "Title"}, {row: 0, col: 5, input: "Long heading overflowing left"}]},
      {kind: "cells.format", sheetId, writes: [{row: 0, col: 5, format: {align: "right"}}]},
      {kind: "sheet.setFreeze", sheetId, rows: 0, cols: 2},
    ]})).status).toBe("committed");
    const {frame} = createWorkbookGridFrame(session.snapshot(), {width: 650, height: 72, scrollLeft, scrollTop: 0},
      {chrome: {rowHeaderWidth: 50, columnHeaderHeight: 24}, overscan: {x: 0, y: 0}});
    expect(frame.cellPanes).toHaveLength(2);
    const frozen = frame.cellPanes.find(item => item.pane.id === "frozen-columns")!;
    const body = frame.cellPanes.find(item => item.pane.id === "body")!;
    expect(frozen.cells).toHaveLength(4);
    expect(body.cells).toHaveLength(8);
    expect(frozen.cells[0]).toMatchObject({textLayoutRect: {left: 0, width: 500}});
    expect(body.cells.filter(cell => cell.centerAcrossRun)).toHaveLength(0);
    expect(body.cells.find(cell => cell.displayValue === "Long heading overflowing left")?.textClipRect).toEqual({left: 500, width: 100});
    expect([...getCanvasOverflowHiddenGridBoundaries(new CanvasRasterFake(13), createSheetCanvasPaintCaches(), frame.layout, frozen.cells).get(0)!]).toEqual([100, 200, 300, 400]);
    expect(getCanvasOverflowHiddenGridBoundaries(new CanvasRasterFake(13), createSheetCanvasPaintCaches(), frame.layout, body.cells).size).toBe(0);
    const painted = [frozen, body].map(({pane, cells}) => {
      const canvas = new CanvasRasterFake(13);
      paintSheetCanvas({canvas, cells, layout: frame.layout, caches: createSheetCanvasPaintCaches(), tables: [],
        viewport: {width: pane.viewportRect.width, height: pane.viewportRect.height, scrollLeft: pane.sheetViewport.left, scrollTop: pane.sheetViewport.top}});
      return canvas;
    });
    expect(painted).toHaveLength(2);
    expect(painted[0].texts).toEqual([{text: "Title", x: 250, align: "center"}]);
    // The short title lies entirely beyond the 200px freeze line and is clipped.
    expect(painted[0].pixels.filter(color => color === "#000000")).toHaveLength(0);
    expect(painted[1].texts).toEqual([{text: "Long heading overflowing left", x: scrollLeft === 0 ? 396 : 296, align: "right"}]);
    expect(painted[1].pixels[12 * 400 + 50]).toBe("#fff");
  } finally {session.dispose();}
});


it.each(["left", "center", "right"] as const)("ends the run at effective %s CF on a follower outside the cell window", async align => {
  const session = createWorkbookSession({rows: 12, cols: 6}, error => {throw error;});
  try {
    await formatRun(session);
    expect((await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "Title"}]})).status).toBe("committed");
    const before = session.snapshot();
    expect((await session.execute({kind: "conditionalFormat.create", sheetId, definition: {
      ranges: [{start: {row: 0, col: 2}, end: {row: 0, col: 2}}], condition: {type: "formula", formula: "=TRUE"}, format: {align},
    }})).status).toBe("committed");
    const cells = buildWorkbookCanvasCells(session.snapshot(), layout, {...window, rowEnd: 0, colEnd: 0});
    expect(cells).toHaveLength(1);
    expect(cells[0]).toMatchObject({textLayoutRect: {left: 0, width: 200}});
    const old = buildWorkbookCanvasCells(before, layout, {...window, rowEnd: 0, colEnd: 0});
    expect(old).toHaveLength(1);
    expect(old[0]).toMatchObject({textLayoutRect: {left: 0, width: 500}});
    expect((await session.execute({kind: "conditionalFormat.create", sheetId, definition: {
      ranges: [{start: {row: 0, col: 0}, end: {row: 0, col: 0}}], condition: {type: "formula", formula: "=TRUE"}, format: {align},
    }})).status).toBe("committed");
    const overridden = buildWorkbookCanvasCells(session.snapshot(), layout, {...window, rowEnd: 0, colEnd: 0});
    expect(overridden).toHaveLength(1);
    expect(overridden[0].textLayoutRect).toBeUndefined();
    expect(overridden[0].textAlign).toBe(align);
  } finally {session.dispose();}
});

it("recomputes a run when a spill grows into a follower and shrinks away", async () => {
  const session = createWorkbookSession({rows: 12, cols: 6}, error => {throw error;});
  try {
    await formatRun(session, 0, 4, 1);
    expect((await session.execute({kind: "cells.write", sheetId, writes: [{row: 1, col: 0, input: "Title"}]})).status).toBe("committed");
    const width = () => {
      const cells = buildWorkbookCanvasCells(session.snapshot(), layout, {...window, rowStart: 1, rowEnd: 1});
      expect(cells).toHaveLength(6);
      return cells[0].textLayoutRect?.width;
    };
    expect(width()).toBe(500);
    expect((await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 1, input: "={1,2;3,4}"}]})).status).toBe("committed");
    expect(width()).toBe(100);
    expect((await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 1, input: "={1,2}"}]})).status).toBe("committed");
    expect(width()).toBe(500);
  } finally {session.dispose();}
});

it("ends a run at a merged follower", async () => {
  const session = createWorkbookSession({rows: 12, cols: 6}, error => {throw error;});
  try {
    await formatRun(session);
    expect((await session.execute({kind: "cells.merge", sheetId, range: {start: {row: 0, col: 2}, end: {row: 0, col: 3}}, mode: "all", coveredContent: "discard"})).status).toBe("committed");
    expect((await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "Title"}]})).status).toBe("committed");
    const cells = buildWorkbookCanvasCells(session.snapshot(), layout, {...window, rowEnd: 0});
    expect(cells).toHaveLength(5);
    expect(cells[0]).toMatchObject({textLayoutRect: {left: 0, width: 200}, textClipRect: {left: 0, width: 200}});
  } finally {session.dispose();}
});

it("keeps cell backgrounds, editor and print geometry while canvas text uses a run", async () => {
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
    expect(canvas[0].textLayoutRect).toEqual({left: 0, top: 0, width: 200, height: 24});
    expect(getGridCellEditorTextAlign({input: "Title", value: "Title", format: {align: "centerAcrossSelection"}})).toBe("center");
    const print = getWorkbookPrintReadModel(snapshot);
    expect(print.sheets).toHaveLength(1); expect(print.sheets[0].cells).toHaveLength(2);
    expect(print.sheets[0].cells[0]).toMatchObject({text: "Title", textAlign: "center", format: {align: "centerAcrossSelection"}});
    const preview = createSpreadsheetPrintPreviewViewModel(print, {measureTextWidthPx: (text, font) => text.length * font.sizePt});
    expect(preview.pages).toHaveLength(1); expect(preview.pages[0].cells).toHaveLength(2);
    expect(preview.pages[0].cells[0]).toMatchObject({text: "Title", textAlign: "center", widthMm: 26.458333333333332});
  } finally {session.dispose();}
});


it("hides the whole run even when every nonempty line is vertically clipped", async () => {
  const session = createWorkbookSession({rows: 12, cols: 6}, error => {throw error;});
  try {
    await formatRun(session);
    expect((await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "Title"}]})).status).toBe("committed");
    const cells = buildWorkbookCanvasCells(session.snapshot(), layout, {...window, rowEnd: 0});
    expect(cells).toHaveLength(6);
    const clipped = [{...cells[0], displayValue: "\n\nTitle", verticalAlign: "top" as const}, ...cells.slice(1)];
    const ctx = new CanvasRasterFake(13), caches = createSheetCanvasPaintCaches();
    const lines = getCanvasCellPaintedTextLayout(ctx, caches, clipped[0]).lines;
    expect(lines).toHaveLength(3);
    expect(lines[2]).toMatchObject({text: "Title", top: 46, bottom: 24});
    const hidden = getCanvasOverflowHiddenGridBoundaries(ctx, caches, layout, clipped);
    expect(hidden.size).toBe(1);
    expect([...hidden.get(0)!]).toEqual([100, 200, 300, 400]);
  } finally {session.dispose();}
});


it("keeps adjacent-run follower blocking identical through full and scrolled windows", async () => {
  const session = createWorkbookSession({rows: 1, cols: 15}, error => {throw error;});
  const wideLayout = buildGridLayoutMetrics({rows: 1, cols: 15, defaultColumnWidth: 100, defaultRowHeight: 24});
  try {
    await formatRun(session, 0, 14);
    expect((await session.execute({kind: "cells.write", sheetId, writes: [
      {row: 0, col: 0, input: "Title"}, {row: 0, col: 3, input: "Second heading"},
    ]})).status).toBe("committed");
    for (const colStart of [0, 3, 5]) {
      const cells = buildWorkbookCanvasCells(session.snapshot(), wideLayout, {rowStart: 0, rowEnd: 0, colStart, colEnd: 14});
      expect(cells).toHaveLength(colStart === 0 ? 15 : colStart === 3 ? 12 : 11);
      const second = cells.filter(cell => cell.displayValue === "Second heading");
      expect(second).toHaveLength(1);
      expect(second[0]).toMatchObject({textLayoutRect: {left: 300, width: 1200}, textClipRect: {left: 300, width: 1200}});
    }
  } finally {session.dispose();}
});

it("caps a hidden-column run at physical column 255 at two scroll positions", async () => {
  const session = createWorkbookSession({rows: 1, cols: 400}, error => {throw error;});
  const hiddenLayout = buildGridLayoutMetrics({rows: 1, cols: 400, defaultColumnWidth: 100, defaultRowHeight: 24,
    columnWidths: {1: 0}});
  try {
    await formatRun(session, 0, 399);
    expect((await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "Title"}]})).status).toBe("committed");
    for (const colStart of [4, 200]) {
      const resolver = createCenterAcrossSelectionRunResolver({columnBoundaries: hiddenLayout.columnBoundaries,
        readCell: (_row, col) => ({centerAcrossSelection: true, hasContent: col === 0, isMerged: false})});
      expect(resolver.resolveRow(0, colStart, colStart + 2)).toEqual([
        {row: 0, ownerCol: 0, endCol: 255, left: 0, width: 25500},
      ]);
      expect(resolver.isFollower(0, 255)).toBe(true);
      expect(resolver.isFollower(0, 256)).toBe(false);
      expect(resolver.ownerRun(0, 256)).toBeUndefined();
      const cells = buildWorkbookCanvasCells(session.snapshot(), hiddenLayout, {rowStart: 0, rowEnd: 0, colStart, colEnd: colStart + 2});
      expect(cells).toHaveLength(4);
      const owners = cells.filter(cell => cell.centerAcrossRun);
      expect(owners).toHaveLength(1);
      expect(owners[0].textLayoutRect).toEqual({left: 0, top: 0, width: 25500, height: 24});
    }
  } finally {session.dispose();}
});

it("memoizes a resolved interval across repeated owner and follower projections without cell reads", () => {
  let reads = 0;
  const resolver = createCenterAcrossSelectionRunResolver({columnBoundaries: [0, 100, 200, 300, 400, 500, 600],
    readCell: (_row, col) => {reads++; return {centerAcrossSelection: true, hasContent: col === 0, isMerged: false};}});
  expect(resolver.resolveRow(0, 1, 4)).toEqual([{row: 0, ownerCol: 0, endCol: 5, left: 0, width: 600}]);
  const initialReads = reads;
  expect(initialReads).toBeGreaterThan(0);
  for (let repeat = 0; repeat < 16; repeat++) {
    expect(resolver.resolveRow(0, 1, 4)).toEqual([{row: 0, ownerCol: 0, endCol: 5, left: 0, width: 600}]);
    expect(resolver.ownerRun(0, 0)).toEqual({row: 0, ownerCol: 0, endCol: 5, left: 0, width: 600});
    expect(resolver.isFollower(0, 4)).toBe(true);
  }
  expect(reads).toBe(initialReads);
});

it("finds A through hidden C content in the backward scan at two scrolled windows", async () => {
  const session = createWorkbookSession({rows: 1, cols: 8}, error => {throw error;});
  const hiddenLayout = buildGridLayoutMetrics({rows: 1, cols: 8, defaultColumnWidth: 100, defaultRowHeight: 24,
    columnWidths: {2: 0}});
  try {
    await formatRun(session, 0, 6);
    expect((await session.execute({kind: "cells.write", sheetId, writes: [
      {row: 0, col: 0, input: "Title"}, {row: 0, col: 2, input: "hidden content"},
    ]})).status).toBe("committed");
    for (const colStart of [4, 5]) {
      const cells = buildWorkbookCanvasCells(session.snapshot(), hiddenLayout, {rowStart: 0, rowEnd: 0, colStart, colEnd: 7});
      expect(cells).toHaveLength(colStart === 4 ? 5 : 4);
      const owners = cells.filter(cell => cell.displayValue !== "");
      expect(owners).toHaveLength(1);
      expect(owners[0]).toMatchObject({displayValue: "Title", textLayoutRect: {left: 0, width: 600}});
      const lines = getCanvasCellPaintedTextLayout(new CanvasRasterFake(13), createSheetCanvasPaintCaches(), owners[0]).lines;
      expect(lines).toHaveLength(1);
      expect(lines[0].anchorX).toBe(300);
    }
  } finally {session.dispose();}
});

it("breaks the backward scan at a merged cell in a scrolled window", async () => {
  const session = createWorkbookSession({rows: 1, cols: 8}, error => {throw error;});
  const wideLayout = buildGridLayoutMetrics({rows: 1, cols: 8, defaultColumnWidth: 100, defaultRowHeight: 24});
  try {
    await formatRun(session, 0, 7);
    expect((await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "Title"}]})).status).toBe("committed");
    expect((await session.execute({kind: "cells.merge", sheetId, range: {start: {row: 0, col: 2}, end: {row: 0, col: 3}}, mode: "all", coveredContent: "discard"})).status).toBe("committed");
    for (const colStart of [5, 6]) {
      const cells = buildWorkbookCanvasCells(session.snapshot(), wideLayout, {rowStart: 0, rowEnd: 0, colStart, colEnd: 7});
      expect(cells).toHaveLength(colStart === 5 ? 3 : 2);
      expect(cells.filter(cell => cell.centerAcrossRun)).toHaveLength(0);
      expect(cells.filter(cell => cell.displayValue !== "")).toHaveLength(0);
    }
  } finally {session.dispose();}
});
