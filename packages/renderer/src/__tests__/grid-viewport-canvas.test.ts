import { describe, expect, it } from "vitest";
import { buildGridLayoutMetrics } from "@msheet/grid-layout";
import { DEFAULT_COL_WIDTH, DEFAULT_ROW_HEIGHT } from "@msheet/core/spreadsheet-defaults";
import {
  createGridViewportCanvasElementModel,
  createGridViewportCanvasHostModel,
  createGridViewportCanvasModel,
  createGridViewportCanvasSurfaceController,
  paintGridViewportCanvasModel,
  paintGridViewportFrame,
  paintGridViewportFrameContext,
} from "../grid-viewport-canvas";
import {
  GRID_ROOT_SCROLLBAR_THUMB_COLOR,
} from "../grid-root-scrollbar-canvas";
import { createGridRootScrollbarModel } from "../grid-root-scrollbar-model";
import { createGridRootScrollModel } from "../grid-root-scroll-model";
import { buildGridRenderTransaction } from "../transaction";
import type { GridFrameModel } from "../grid-frame-model";
import type {
  GridCanvasContext2D,
  GridCanvasSurface,
  GridCanvasTextAlign,
  GridCanvasTextBaseline,
  GridCanvasTextMetrics,
} from "../canvas";
import type { PlacedOverlayCanvasCommand } from "../overlay-commands";
import { createSheetCanvasPaintCaches } from "../sheet-canvas";
import { NORMAL_GRID_PAGE_LAYOUT_VIEW_MODEL } from "../page-layout-view-model";
import { createWorkbookSession } from "@msheet/session";
import { createWorkbookGridFrame } from "../workbook-grid-frame";
import { buildWorkbookCanvasCells } from "../workbook-canvas-cell-source";
import { createWorkbookGridWindowInput } from "../workbook-grid-window";
import { drawCellText } from "../sheet-canvas-cell-paint";

type CanvasOperation =
  | { type: "beginPath" }
  | { type: "clearRect"; height: number; width: number; x: number; y: number }
  | { type: "clip" }
  | { type: "drawImage"; height: number | undefined; width: number | undefined; x: number; y: number }
  | { type: "fillRect"; fillStyle: unknown; height: number; width: number; x: number; y: number }
  | { type: "fillText"; fillStyle: unknown; text: string; x: number; y: number }
  | { type: "rect"; height: number; width: number; x: number; y: number }
  | { type: "restore" }
  | { type: "save" }
  | { type: "setTransform"; a: number; d: number }
  | { type: "translate"; x: number; y: number };

const chrome = {
  columnHeaderHeight: 24,
  rowHeaderWidth: 50,
};

function createLayout() {
  return buildGridLayoutMetrics({
    cols: 10,
    rows: 20,
    defaultColumnWidth: DEFAULT_COL_WIDTH,
    defaultRowHeight: DEFAULT_ROW_HEIGHT,
  });
}

describe("grid viewport canvas renderer", () => {
  it("paints neighbour fills before overflow text on full and incremental frames with an unchanged render key", async () => {
    const session = createWorkbookSession({rows: 1, cols: 3}, error => {throw error;});
    try {
      expect((await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "Long heading"}]})).status).toBe("committed");
      expect((await session.execute({kind: "cells.format", sheetId: "sheet-1", writes: [{row: 0, col: 1, format: {bgColor: "#ffff00"}}]})).status).toBe("committed");
      const {frame, foregroundCacheKey} = createWorkbookGridFrame(session.snapshot(),
        {width: 350, height: 48, scrollLeft: 0, scrollTop: 0}, {chrome, overscan: {x: 0, y: 0}});
      expect(frame.cellPanes).toHaveLength(1);
      expect(frame.cellPanes[0].cells).toHaveLength(3);
      expect(frame.cellPanes[0].cells[0].textClipRect).toEqual({left: 0, width: 300});
      const visible = createCanvasHarness(), overlay = createCanvasHarness();
      const surface = createGridViewportCanvasSurfaceController({canvas: visible.canvas, overlayCanvas: overlay.canvas});
      const paints = () => visible.ctx.operations.flatMap(operation =>
        operation.type === "fillRect" && ["#ffff00", "#00ff00"].includes(String(operation.fillStyle))
          ? [operation.fillStyle] : operation.type === "fillText" && operation.text === "Long heading" ? [operation.text] : []);
      surface.paint({model: createGridViewportCanvasModel({frameModel: frame, foregroundCacheKey}), paintCacheKey: "font"});
      expect(paints()).toEqual(["#ffff00", "Long heading"]);
      visible.ctx.operations.length = 0;
      // Exercise the renderer's supported background-only update under its existing content key.
      const nextFrame = {...frame, cellPanes: frame.cellPanes.map(pane => ({...pane,
        cells: pane.cells.map(cell => cell.bounds.topLeft.col === 1 ? {...cell, backgroundColor: "#00ff00"} : cell),
      }))};
      surface.paint({model: createGridViewportCanvasModel({frameModel: nextFrame, foregroundCacheKey}), paintCacheKey: "font"});
      expect(paints()).toEqual(["#00ff00", "Long heading"]);
      expect(visible.ctx.operations.filter(operation => operation.type === "clearRect")).toEqual([]);
    } finally {session.dispose();}
  });

  it.each([
    { name: "unfilled left neighbour at HEAD", row: 0, col: 2, textAlign: "right" as const, filled: [], icon: false, clipLeft: 0, clipWidth: 300 },
    { name: "Excel row 6", row: 5, col: 2, textAlign: "right" as const, filled: [1], icon: false, clipLeft: 0, clipWidth: 300 },
    { name: "Excel row 7", row: 6, col: 1, textAlign: "center" as const, filled: [0, 2], icon: false, clipLeft: 0, clipWidth: 300 },
    { name: "icon slot", row: 5, col: 2, textAlign: "right" as const, filled: [1], icon: true, clipLeft: 220, clipWidth: 80 },
  ])("paints the model overflow clip for $name", async ({ row, col, textAlign, filled, icon, clipLeft, clipWidth }) => {
    const session = createWorkbookSession({ rows: 7, cols: 3 }, error => { throw error; });
    try {
      expect((await session.execute({ kind: "workbook.batch", commands: [
        { kind: "cells.write", sheetId: "sheet-1", writes: [{ row, col, input: "Long overflowing heading across neighbours" }] },
        { kind: "cells.format", sheetId: "sheet-1", writes: [
          { row, col, format: { align: textAlign } },
          ...filled.map(col => ({ row, col, format: { bgColor: "#ffff00" } })),
        ] },
      ] })).status).toBe("committed");
      const snapshot = session.snapshot();
      const { layout } = createWorkbookGridWindowInput(snapshot);
      const cells = buildWorkbookCanvasCells(snapshot, layout, { rowStart: row, rowEnd: row, colStart: 0, colEnd: 2 });
      expect(cells).toHaveLength(3);
      const source = cells[col];
      expect(source.textClipRect).toEqual({ left: 0, width: 300 });
      const cell = icon ? { ...source, iconSet: { iconSet: "3Arrows" as const, iconIndex: 1 as const, showValue: true } } : source;
      const ctx = new FakeCanvasContext();
      const caches = createSheetCanvasPaintCaches();
      drawCellText(ctx, caches.textLayout, caches.fontMetrics, caches.textWidths, cell, 0, row * 24);
      expect(ctx.operations.filter(operation => operation.type === "rect")).toEqual([
        { type: "rect", x: clipLeft, y: 0, width: clipWidth, height: 24 },
      ]);
      expect(ctx.operations.filter(operation => operation.type === "fillText")).toHaveLength(1);
    } finally { session.dispose(); }
  });

  it("clips repeated incremental overflow painting to the union of cleared neighbour cells", async () => {
    const session = createWorkbookSession({ rows: 1, cols: 5 }, error => { throw error; });
    try {
      expect((await session.execute({ kind: "cells.write", sheetId: "sheet-1", writes: [
        { row: 0, col: 0, input: "Long heading across several neighbours" },
      ] })).status).toBe("committed");
      const { frame, foregroundCacheKey } = createWorkbookGridFrame(session.snapshot(),
        { width: 550, height: 48, scrollLeft: 0, scrollTop: 0 }, { chrome, overscan: { x: 0, y: 0 } });
      expect(frame.cellPanes).toHaveLength(1);
      expect(frame.cellPanes[0].cells).toHaveLength(5);
      const visible = createCanvasHarness(), overlay = createCanvasHarness();
      const surface = createGridViewportCanvasSurfaceController({ canvas: visible.canvas, overlayCanvas: overlay.canvas });
      surface.paint({ model: createGridViewportCanvasModel({ frameModel: frame, foregroundCacheKey }), paintCacheKey: "font" });
      for (const color of ["#ffff00", "#00ff00", "#ffff00"]) {
        visible.ctx.operations.length = 0;
        const nextFrame = { ...frame, cellPanes: frame.cellPanes.map(pane => ({ ...pane,
          cells: pane.cells.map(cell => [1, 3].includes(cell.bounds.topLeft.col) ? { ...cell, backgroundColor: color } : cell),
        })) };
        surface.paint({ model: createGridViewportCanvasModel({ frameModel: nextFrame, foregroundCacheKey }), paintCacheKey: "font" });
        const clipsAtText = getClipPathsAtText(visible.ctx.operations);
        expect(clipsAtText).toEqual([[
          [{ type: "rect", x: 50, y: 24, width: 500, height: 24 }],
          [
            { type: "rect", x: 100, y: 0, width: 100, height: 24 },
            { type: "rect", x: 300, y: 0, width: 100, height: 24 },
          ],
          [{ type: "rect", x: 0, y: 0, width: 500, height: 24 }],
        ]]);
        expect(visible.ctx.operations.filter(operation => operation.type === "fillRect" && operation.fillStyle === "#fff")).toEqual([
          { type: "fillRect", fillStyle: "#fff", x: 100, y: 0, width: 100, height: 24 },
          { type: "fillRect", fillStyle: "#fff", x: 300, y: 0, width: 100, height: 24 },
        ]);
      }
    } finally { session.dispose(); }
  });

  it.each([
    { textAlign: "right" as const, anchorX: 596, clipWidth: 200 },
    { textAlign: "center" as const, anchorX: 550, clipWidth: 500 },
  ])("keeps $textAlign overflow paint alignment at the pane window start", async ({ textAlign, anchorX, clipWidth }) => {
    const session = createWorkbookSession({ rows: 1, cols: 20 }, error => { throw error; });
    try {
      expect((await session.execute({ kind: "workbook.batch", commands: [
        { kind: "cells.write", sheetId: "sheet-1", writes: [{ row: 0, col: 5, input: "Long overflowing heading" }] },
        { kind: "cells.format", sheetId: "sheet-1", writes: [{ row: 0, col: 5, format: { align: textAlign } }] },
      ] })).status).toBe("committed");
      const snapshot = session.snapshot();
      const { layout } = createWorkbookGridWindowInput(snapshot);
      const cells = buildWorkbookCanvasCells(snapshot, layout, { rowStart: 0, rowEnd: 0, colStart: 5, colEnd: 8 });
      expect(cells).toHaveLength(4);
      const ctx = new FakeCanvasContext();
      const caches = createSheetCanvasPaintCaches();
      drawCellText(ctx, caches.textLayout, caches.fontMetrics, caches.textWidths, cells[0], 0, 0);
      expect(ctx.textAlign).toBe(textAlign);
      const text = ctx.operations.filter(operation => operation.type === "fillText");
      expect(text).toHaveLength(1);
      expect(text[0]).toMatchObject({ text: "Long overflowing heading", x: anchorX });
      // The model includes one left neighbour beyond the window; pane clipping
      // limits visible pixels separately. Keep the source-cell text anchor.
      expect(ctx.operations.filter(operation => operation.type === "rect")).toEqual([
        { type: "rect", x: 400, y: 0, width: clipWidth, height: 24 },
      ]);
      expect(ctx.operations.slice(1, 4).map(operation => operation.type)).toEqual(["beginPath", "rect", "clip"]);
    } finally { session.dispose(); }
  });

  it.each([
    { hidden: [4], scrollLeft: 640, clipLeft: 300, cellCount: 19 },
    { hidden: [3, 4], scrollLeft: 540, clipLeft: 200, cellCount: 18 },
  ])("keeps right overflow alignment past hidden neighbours $hidden at the frame window start", async ({ hidden, scrollLeft, clipLeft, cellCount }) => {
    const session = createWorkbookSession({ rows: 1, cols: 20 }, error => { throw error; });
    try {
      const heading = "A long right-aligned heading that overflows the five hundred pixel cell and reaches into its neighbours";
      expect((await session.execute({ kind: "workbook.batch", commands: [
        { kind: "sheet.setAxisVisibility", sheetId: "sheet-1", axis: "column", writes: hidden.map(index => ({ index, hidden: true })) },
        { kind: "sheet.setDimensions", sheetId: "sheet-1", axis: "column", writes: [{ index: 5, size: 500 }] },
        { kind: "cells.write", sheetId: "sheet-1", writes: [{ row: 0, col: 5, input: heading }] },
        { kind: "cells.format", sheetId: "sheet-1", writes: [{ row: 0, col: 5, format: { align: "right" } }] },
      ] })).status).toBe("committed");
      const snapshot = session.snapshot();
      const { frame } = createWorkbookGridFrame(snapshot,
        { width: 260, height: 48, scrollLeft, scrollTop: 0 }, { chrome });
      expect(frame.cellPanes).toHaveLength(1);
      expect(frame.cellPanes[0].pane.window.colStart).toBe(5);
      const cells = frame.cellPanes[0].cells.filter(cell => cell.displayValue === heading);
      expect(cells).toHaveLength(1);
      expect(cells[0].textClipRect).toEqual({ left: clipLeft, width: 600 });
      const unbounded = buildWorkbookCanvasCells(snapshot, frame.layout,
        { rowStart: 0, rowEnd: 0, colStart: 0, colEnd: 19 });
      expect(unbounded).toHaveLength(cellCount);
      const unboundedHeading = unbounded.filter(cell => cell.displayValue === heading);
      expect(unboundedHeading).toHaveLength(1);
      for (const cell of [cells[0], unboundedHeading[0]]) {
        const ctx = new FakeCanvasContext();
        const caches = createSheetCanvasPaintCaches();
        drawCellText(ctx, caches.textLayout, caches.fontMetrics, caches.textWidths, cell, scrollLeft, 0);
        expect(ctx.textAlign).toBe("right");
        const text = ctx.operations.filter(operation => operation.type === "fillText");
        expect(text).toHaveLength(1);
        expect(text[0]).toMatchObject({ text: heading, x: 256 });
      }
    } finally { session.dispose(); }
  });

  it("keeps the merged anchor's left overflow clip and right paint anchor outside the window", async () => {
    const session = createWorkbookSession({ rows: 1, cols: 20 }, error => { throw error; });
    try {
      const heading = "A long right-aligned heading that overflows the merged cell from D1 through G1";
      expect((await session.execute({ kind: "workbook.batch", commands: [
        { kind: "cells.merge", sheetId: "sheet-1", range: { start: { row: 0, col: 3 }, end: { row: 0, col: 6 } }, mode: "all", coveredContent: "reject" },
        { kind: "cells.write", sheetId: "sheet-1", writes: [{ row: 0, col: 3, input: heading }] },
        { kind: "cells.format", sheetId: "sheet-1", writes: [{ row: 0, col: 3, format: { align: "right" } }] },
      ] })).status).toBe("committed");
      const snapshot = session.snapshot();
      const { layout } = createWorkbookGridWindowInput(snapshot);
      const cells = buildWorkbookCanvasCells(snapshot, layout, { rowStart: 0, rowEnd: 0, colStart: 5, colEnd: 8 });
      expect(cells).toHaveLength(3);
      expect(cells[0]).toMatchObject({
        displayValue: heading, textAlign: "right",
        rect: { left: 300, top: 0, width: 400, height: 24 },
        textClipRect: { left: 200, width: 500 },
      });
      const ctx = new FakeCanvasContext();
      const caches = createSheetCanvasPaintCaches();
      drawCellText(ctx, caches.textLayout, caches.fontMetrics, caches.textWidths, cells[0], 0, 0);
      expect(ctx.textAlign).toBe("right");
      const text = ctx.operations.filter(operation => operation.type === "fillText");
      expect(text).toHaveLength(1);
      expect(text[0]).toMatchObject({ text: heading, x: 696 });
    } finally { session.dispose(); }
  });

  it("repaints overflow reaching an exposed foreground strip beyond the owning cell", async () => {
    const session = createWorkbookSession({ rows: 1, cols: 20 }, error => { throw error; });
    try {
      const heading = "A heading long enough to reach the pane edge";
      expect((await session.execute({ kind: "cells.write", sheetId: "sheet-1",
        writes: [{ row: 0, col: 0, input: heading }],
      })).status).toBe("committed");
      const snapshot = session.snapshot();
      const createModel = (scrollLeft: number) => {
        const { frame, foregroundCacheKey } = createWorkbookGridFrame(snapshot,
          { width: 260, height: 48, scrollLeft, scrollTop: 0 },
          { chrome, overscan: { x: 0, y: 0 } });
        return createGridViewportCanvasModel({ frameModel: frame, foregroundCacheKey });
      };
      const visible = createCanvasHarness();
      const overlay = createCanvasHarness();
      const surface = createGridViewportCanvasSurfaceController({ canvas: visible.canvas, overlayCanvas: overlay.canvas });
      surface.paint({ model: createModel(0), paintCacheKey: "font-1" });
      visible.ctx.operations.length = 0;
      surface.paint({ model: createModel(10), paintCacheKey: "font-1" });
      expect(visible.ctx.operations.filter(operation => operation.type === "drawImage")).toHaveLength(1);
      const text = visible.ctx.operations.filter(operation => operation.type === "fillText" && operation.text === heading);
      expect(text).toHaveLength(1);
      expect(text[0]).toMatchObject({ text: heading, x: -6 });
    } finally { session.dispose(); }
  });

  it("paints replacement draft highlights in both independently scrolled split panes", () => {
    const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
    session.beginEdit("=B2:C3");
    const {frame} = createWorkbookGridFrame(session.snapshot(),
      {width: 700, height: 300, scrollLeft: 20, scrollTop: 0}, {
        splitPane: {activePaneId: "right", preference: {verticalRatio: 0.5}, scrolls: {
          left: {scrollLeft: 0, scrollTop: 0}, right: {scrollLeft: 20, scrollTop: 0},
        }},
      });
    const ctx = new FakeCanvasContext();
    paintGridViewportFrameContext({ctx, frameModel: frame, paintCaches: createSheetCanvasPaintCaches()});
    const locations = new Map<number, number[]>();
    let translation = {x: 0, y: 0};
    const stack: typeof translation[] = [];
    for (const operation of ctx.operations) {
      if (operation.type === "save") stack.push({...translation});
      if (operation.type === "restore") translation = stack.pop()!;
      if (operation.type === "translate") translation = {x: translation.x + operation.x, y: translation.y + operation.y};
      if (operation.type === "fillRect" && operation.fillStyle === "#4285f4") {
        const xs = locations.get(translation.x) ?? [];
        xs.push(operation.x); locations.set(translation.x, xs);
      }
    }
    const panes = frame.renderTransaction.cellPanes;
    expect(panes).toHaveLength(2);
    expect(locations.size).toBe(2);
    const left = locations.get(panes[0].viewportRect.left)!, right = locations.get(panes[1].viewportRect.left)!;
    expect(left.length).toBeGreaterThan(4);
    expect(right).toEqual(left.map(x => x - 20));
    for (const pane of panes) {
      expect(ctx.operations.some((operation, index) => operation.type === "rect"
        && operation.x === pane.viewportRect.left && operation.y === pane.viewportRect.top
        && operation.width === pane.viewportRect.width && operation.height === pane.viewportRect.height
        && ctx.operations[index + 1]?.type === "clip")).toBe(true);
    }
    session.dispose();
  });

  it("creates a viewport canvas element model", () => {
    expect(createGridViewportCanvasElementModel({
      viewport: {
        height: 160,
        scrollLeft: 0,
        scrollTop: 0,
        width: 260,
      },
    })).toEqual({
      className: "absolute left-0 top-0 pointer-events-auto",
      style: {
        height: "160px",
        left: "0",
        pointerEvents: "auto",
        position: "absolute",
        top: "0",
        transform: "translateZ(0)",
        willChange: "transform",
        width: "260px",
      },
      testId: "grid-viewport-canvas",
    });
  });

  it("creates a viewport canvas host model", () => {
    expect(createGridViewportCanvasHostModel({
      viewport: {
        height: 160,
        scrollLeft: 0,
        scrollTop: 0,
        width: 260,
      },
    })).toEqual({
      canvas: {
        className: "absolute left-0 top-0 pointer-events-auto",
        style: {
          height: "160px",
          left: "0",
          pointerEvents: "auto",
          position: "absolute",
          top: "0",
          transform: "translateZ(0)",
          willChange: "transform",
          width: "260px",
        },
        testId: "grid-viewport-canvas",
      },
      overlayCanvas: {
        className: "absolute left-0 top-0 pointer-events-none",
        style: {
          height: "160px",
          left: "0",
          pointerEvents: "none",
          position: "absolute",
          top: "0",
          transform: "translateZ(0)",
          willChange: "transform",
          width: "260px",
        },
        testId: "grid-viewport-overlay-canvas",
      },
      root: {
        ariaHidden: true,
        className: "sticky left-0 top-0 z-[1] h-0 w-0",
        style: {
          height: "0",
          left: "0",
          position: "sticky",
          top: "0",
          width: "0",
          zIndex: 1,
        },
      },
    });
  });

  it("creates a viewport canvas model from a frame model", () => {
    const layout = createLayout();
    const transaction = buildGridRenderTransaction({
      chrome,
      layout,
      viewport: {
        height: 160,
        scrollLeft: 0,
        scrollTop: 0,
        width: 260,
      },
    });
    const frameModel = createFrameModel({
      layout,
      overlayCommandGroups: [],
      transaction,
    });

    expect(createGridViewportCanvasModel({
      frameModel,
      paintCacheKey: "font-version-1",
      scrollbarModel: undefined,
    })).toEqual({
      host: {
        canvas: {
          className: "absolute left-0 top-0 pointer-events-auto",
          style: {
            height: "160px",
            left: "0",
            pointerEvents: "auto",
            position: "absolute",
            top: "0",
            transform: "translateZ(0)",
            willChange: "transform",
            width: "260px",
          },
          testId: "grid-viewport-canvas",
        },
        overlayCanvas: {
          className: "absolute left-0 top-0 pointer-events-none",
          style: {
            height: "160px",
            left: "0",
            pointerEvents: "none",
            position: "absolute",
            top: "0",
            transform: "translateZ(0)",
            willChange: "transform",
            width: "260px",
          },
          testId: "grid-viewport-overlay-canvas",
        },
        root: {
          ariaHidden: true,
          className: "sticky left-0 top-0 z-[1] h-0 w-0",
          style: {
            height: "0",
            left: "0",
            position: "sticky",
            top: "0",
            width: "0",
            zIndex: 1,
          },
        },
      },
      frameModel,
      paintCacheKey: "font-version-1",
      viewport: transaction.viewport,
    });
  });

  it("paints renderer-owned scrollbar thumbs above the grid frame without tracks", () => {
    const { canvas, ctx } = createCanvasHarness();
    const layout = createLayout();
    const transaction = buildGridRenderTransaction({
      chrome,
      layout,
      viewport: {
        height: 160,
        scrollLeft: 120,
        scrollTop: 80,
        width: 260,
      },
    });
    const scrollbarModel = createGridRootScrollbarModel({
      model: createGridRootScrollModel({
        contentSize: {
          height: chrome.columnHeaderHeight + layout.height,
          width: chrome.rowHeaderWidth + layout.width,
        },
        viewportSize: transaction.viewport,
      }),
      scroll: transaction.viewport,
    });

    paintGridViewportCanvasModel({
      canvas,
      model: createGridViewportCanvasModel({
        frameModel: createFrameModel({
          layout,
          overlayCommandGroups: [],
          transaction,
        }),
        scrollbarModel,
      }),
      paintCaches: createSheetCanvasPaintCaches(),
    });

    const headerPaintIndex = ctx.operations.findIndex((operation) =>
      operation.type === "fillRect" && operation.fillStyle === "#f9fafb"
    );
    const scrollbarTrackIndex = ctx.operations.findIndex((operation) =>
      operation.type === "fillRect"
      && operation.fillStyle === "rgba(95, 99, 104, 0.14)"
    );
    const scrollbarThumbIndex = ctx.operations.findIndex((operation) =>
      operation.type === "fillRect"
      && operation.fillStyle === GRID_ROOT_SCROLLBAR_THUMB_COLOR
    );

    expect(scrollbarTrackIndex).toBe(-1);
    expect(scrollbarThumbIndex).toBeGreaterThan(headerPaintIndex);
  });

  it("paints a viewport canvas model", () => {
    const { canvas, ctx } = createCanvasHarness();
    const layout = createLayout();
    const transaction = buildGridRenderTransaction({
      chrome,
      layout,
      viewport: {
        height: 160,
        scrollLeft: 0,
        scrollTop: 0,
        width: 260,
      },
    });
    const frameModel = createFrameModel({
      layout,
      overlayCommandGroups: [],
      transaction,
    });

    paintGridViewportCanvasModel({
      canvas,
      model: createGridViewportCanvasModel({ frameModel }),
      paintCaches: createSheetCanvasPaintCaches(),
      pixelRatio: 2,
    });

    expect(canvas.width).toBe(520);
    expect(canvas.height).toBe(320);
    expect(ctx.operations).toContainEqual({ type: "setTransform", a: 2, d: 2 });
  });

  it("paints through a viewport canvas surface controller", () => {
    const { canvas, ctx } = createCanvasHarness();
    const layout = createLayout();
    const transaction = buildGridRenderTransaction({
      chrome,
      layout,
      viewport: {
        height: 160,
        scrollLeft: 0,
        scrollTop: 0,
        width: 260,
      },
    });
    const frameModel = createFrameModel({
      layout,
      overlayCommandGroups: [],
      transaction,
    });
    let pixelRatio = 2;
    const surface = createGridViewportCanvasSurfaceController({
      canvas,
      getPixelRatio: () => pixelRatio,
    });

    surface.paint({
      model: createGridViewportCanvasModel({ frameModel }),
      paintCacheKey: 0,
    });

    expect(canvas.width).toBe(520);
    expect(canvas.height).toBe(320);
    expect(ctx.operations).toContainEqual({ type: "setTransform", a: 2, d: 2 });

    pixelRatio = 1;
    surface.paint({
      model: createGridViewportCanvasModel({ frameModel }),
      paintCacheKey: 0,
    });

    expect(canvas.width).toBe(260);
    expect(canvas.height).toBe(160);
    expect(ctx.operations).toContainEqual({ type: "setTransform", a: 1, d: 1 });
  });

  it("reuses the cached foreground for selection-only frame changes", () => {
    const visible = createCanvasHarness();
    const cacheSurfaces = Array.from({ length: 4 }, () => createCanvasHarness());
    let nextCacheSurface = 0;
    const layout = createLayout();
    const transaction = buildGridRenderTransaction({
      chrome,
      layout,
      viewport: {
        height: 160,
        scrollLeft: 0,
        scrollTop: 0,
        width: 260,
      },
    });
    const firstFrame = createFrameModel({
      layout,
      overlayCommandGroups: [],
      transaction,
    });
    const surface = createGridViewportCanvasSurfaceController({
      canvas: visible.canvas,
      createCacheCanvas: () => cacheSurfaces[nextCacheSurface++]!.canvas,
    });

    surface.paint({
      model: createGridViewportCanvasModel({
        foregroundCacheKey: "document-1",
        frameModel: firstFrame,
      }),
      paintCacheKey: "font-1",
    });
    surface.paint({
      model: createGridViewportCanvasModel({
        foregroundCacheKey: "document-1",
        frameModel: {
          ...firstFrame,
          headerSelection: {
            ranges: [{
              start: { row: 1, col: 1 },
              end: { row: 1, col: 1 },
            }],
          },
        },
      }),
      paintCacheKey: "font-1",
    });

    expect(cacheSurfaces[0]!.ctx.operations.filter((operation) =>
      operation.type === "clearRect"
    )).toHaveLength(1);
    expect(visible.ctx.operations.filter((operation) =>
      operation.type === "drawImage"
    )).toHaveLength(2);

    surface.paint({
      model: createGridViewportCanvasModel({
        foregroundCacheKey: "document-2",
        frameModel: firstFrame,
      }),
      paintCacheKey: "font-1",
    });
    expect(cacheSurfaces.slice(0, 2).flatMap(({ ctx }) =>
      ctx.operations.filter((operation) => operation.type === "clearRect")
    )).toHaveLength(2);
  });

  it("fully repaints instead of resampling gridlines across fractional device pixels", () => {
    const visible = createCanvasHarness();
    const overlay = createCanvasHarness();
    const layout = createLayout();
    const createModel = (scrollTop: number) => {
      const transaction = buildGridRenderTransaction({
        chrome,
        layout,
        viewport: {
          height: 160,
          scrollLeft: 0,
          scrollTop,
          width: 260,
        },
      });
      return createGridViewportCanvasModel({
        foregroundCacheKey: "document-1",
        frameModel: createFrameModel({
          layout,
          overlayCommandGroups: [],
          transaction,
        }),
      });
    };
    const surface = createGridViewportCanvasSurfaceController({
      canvas: visible.canvas,
      getPixelRatio: () => 2,
      overlayCanvas: overlay.canvas,
    });

    surface.paint({ model: createModel(0), paintCacheKey: "font-1" });
    visible.ctx.operations.length = 0;
    surface.paint({ model: createModel(17.3), paintCacheKey: "font-1" });

    expect(visible.ctx.operations.some((operation) =>
      operation.type === "drawImage"
    )).toBe(false);
    expect(visible.ctx.operations.some((operation) =>
      operation.type === "clearRect"
    )).toBe(true);
  });

  it("keeps incremental canvas scrolling for device-pixel-aligned deltas", () => {
    const visible = createCanvasHarness();
    const overlay = createCanvasHarness();
    const layout = createLayout();
    const createModel = (scrollTop: number) => {
      const transaction = buildGridRenderTransaction({
        chrome,
        layout,
        viewport: {
          height: 160,
          scrollLeft: 0,
          scrollTop,
          width: 260,
        },
      });
      return createGridViewportCanvasModel({
        foregroundCacheKey: "document-1",
        frameModel: createFrameModel({
          layout,
          overlayCommandGroups: [],
          transaction,
        }),
      });
    };
    const surface = createGridViewportCanvasSurfaceController({
      canvas: visible.canvas,
      getPixelRatio: () => 2,
      overlayCanvas: overlay.canvas,
    });

    surface.paint({ model: createModel(0), paintCacheKey: "font-1" });
    visible.ctx.operations.length = 0;
    surface.paint({ model: createModel(17.5), paintCacheKey: "font-1" });

    expect(visible.ctx.operations.some((operation) =>
      operation.type === "drawImage"
    )).toBe(true);
  });

  it("starts an independent clipping path for every split pane", () => {
    const { ctx } = createCanvasHarness();
    const layout = createLayout();
    const transaction = buildGridRenderTransaction({
      chrome,
      layout,
      splitPane: {
        activePaneId: "bottom-right",
        preference: {
          horizontalRatio: 0.5,
          verticalRatio: 0.5,
        },
        scrolls: {
          "top-left": { scrollLeft: 0, scrollTop: 0 },
          "top-right": { scrollLeft: 100, scrollTop: 0 },
          "bottom-left": { scrollLeft: 0, scrollTop: 100 },
          "bottom-right": { scrollLeft: 100, scrollTop: 100 },
        },
      },
      viewport: {
        height: 260,
        scrollLeft: 100,
        scrollTop: 100,
        width: 460,
      },
    });

    paintGridViewportFrameContext({
      ctx,
      frameModel: createFrameModel({
        layout,
        overlayCommandGroups: [],
        transaction,
      }),
      paintCaches: createSheetCanvasPaintCaches(),
    });

    for (const pane of transaction.cellPanes) {
      const clipRectIndex = ctx.operations.findIndex((operation, index) =>
        operation.type === "rect"
        && operation.x === pane.viewportRect.left
        && operation.y === pane.viewportRect.top
        && operation.width === pane.viewportRect.width
        && operation.height === pane.viewportRect.height
        && ctx.operations[index - 1]?.type === "beginPath"
        && ctx.operations[index + 1]?.type === "clip"
      );
      expect(clipRectIndex).toBeGreaterThan(-1);
    }
  });

  it("owns canvas sizing and paints body, overlays, headers, and corner in transaction order", () => {
    const { canvas, ctx } = createCanvasHarness();
    const layout = createLayout();
    const transaction = buildGridRenderTransaction({
      chrome,
      layout,
      viewport: {
        height: 160,
        scrollLeft: 0,
        scrollTop: 0,
        width: 260,
      },
    });
    const overlayCommands: PlacedOverlayCanvasCommand[] = [{
      command: {
        color: "#ef4444",
        kind: "fillRect",
        rect: { left: 12, top: 10, width: 7, height: 5 },
      },
      stickyX: false,
      stickyY: false,
    }];

    paintGridViewportFrame({
      canvas,
      frameModel: createFrameModel({
        layout,
        overlayCommandGroups: [overlayCommands],
        transaction,
      }),
      paintCaches: createSheetCanvasPaintCaches(),
      pixelRatio: 2,
    });

    expect(canvas.width).toBe(520);
    expect(canvas.height).toBe(320);
    expect(ctx.operations).toContainEqual({ type: "setTransform", a: 2, d: 2 });

    const overlayPaintIndex = ctx.operations.findIndex((operation) =>
      operation.type === "fillRect" && operation.fillStyle === "#ef4444"
    );
    const columnHeaderPaintIndex = ctx.operations.findIndex((operation) =>
      operation.type === "fillRect" && operation.fillStyle === "#f9fafb"
    );

    expect(overlayPaintIndex).toBeGreaterThan(-1);
    expect(columnHeaderPaintIndex).toBeGreaterThan(overlayPaintIndex);
    expect(ctx.operations).toContainEqual({
      type: "rect",
      height: transaction.sheetSurfaceRect.height,
      width: transaction.sheetSurfaceRect.width,
      x: transaction.sheetSurfaceRect.left,
      y: transaction.sheetSurfaceRect.top,
    });
  });

  it("clips overlay commands through their owning frozen pane before painting headers", () => {
    const ctx = new FakeCanvasContext();
    const layout = createLayout();
    const transaction = buildGridRenderTransaction({
      chrome,
      freeze: { frozenColumns: 1, frozenRows: 1 },
      layout,
      viewport: {
        height: 180,
        scrollLeft: DEFAULT_COL_WIDTH * 2,
        scrollTop: DEFAULT_ROW_HEIGHT * 3,
        width: 360,
      },
    });
    const frozenColumnPane = transaction.cellPanes.find((pane) => pane.id === "frozen-columns");
    if (!frozenColumnPane) throw new Error("Expected frozen column pane");

    const frozenColumnOverlay: PlacedOverlayCanvasCommand = {
      command: {
        color: "#22c55e",
        kind: "fillRect",
        rect: {
          left: transaction.viewport.scrollLeft,
          top: transaction.viewport.scrollTop + transaction.freeze.height + 10,
          width: 8,
          height: 6,
        },
      },
      stickyLeftOffset: transaction.viewport.scrollLeft,
      stickyX: true,
      stickyY: false,
    };

    paintGridViewportFrameContext({
      ctx,
      frameModel: createFrameModel({
        layout,
        overlayCommandGroups: [[frozenColumnOverlay]],
        transaction,
        visibleWindow: {
          colEnd: 4,
          colStart: 0,
          rowEnd: 8,
          rowStart: 0,
        },
      }),
      paintCaches: createSheetCanvasPaintCaches(),
      pixelRatio: 1,
    });

    const paneClipIndex = ctx.operations.findIndex((operation) =>
      operation.type === "rect"
      && operation.x === frozenColumnPane.viewportRect.left
      && operation.y === frozenColumnPane.viewportRect.top
      && operation.width === frozenColumnPane.viewportRect.width
      && operation.height === frozenColumnPane.viewportRect.height
    );
    const overlayPaintIndex = ctx.operations.findIndex((operation) =>
      operation.type === "fillRect" && operation.fillStyle === "#22c55e"
    );
    const headerPaintIndex = ctx.operations.findIndex((operation, index) =>
      index > overlayPaintIndex
      && operation.type === "fillRect"
      && operation.fillStyle === "#f9fafb"
    );

    expect(paneClipIndex).toBeGreaterThan(-1);
    expect(overlayPaintIndex).toBeGreaterThan(paneClipIndex);
    expect(ctx.operations).toContainEqual({
      type: "fillRect",
      fillStyle: "#22c55e",
      height: 6,
      width: 8,
      x: 0,
      y: 10,
    });
    expect(headerPaintIndex).toBeGreaterThan(overlayPaintIndex);
  });
});

function createFrameModel({
  layout,
  overlayCommandGroups,
  transaction,
  visibleWindow = {
    colEnd: 2,
    colStart: 0,
    rowEnd: 4,
    rowStart: 0,
  },
}: {
  layout: ReturnType<typeof createLayout>;
  overlayCommandGroups: readonly (readonly PlacedOverlayCanvasCommand[])[];
  transaction: ReturnType<typeof buildGridRenderTransaction>;
  visibleWindow?: GridFrameModel["visibleWindow"];
}): GridFrameModel {
  return {
    cellPanes: transaction.cellPanes.map((pane) => ({ pane, cells: [] })),
    headerSelection: { ranges: [] },
    layout,
    overlayCommandGroups,
    pageLayout: NORMAL_GRID_PAGE_LAYOUT_VIEW_MODEL,
    renderTransaction: transaction,
    showGridlines: true,
    tableRegions: [],
    visibleWindow,
  };
}

function createCanvasHarness(): { canvas: GridCanvasSurface; ctx: FakeCanvasContext } {
  const ctx = new FakeCanvasContext();
  return {
    canvas: {
      height: 0,
      width: 0,
      getContext: () => ctx,
    },
    ctx,
  };
}

class FakeCanvasContext implements GridCanvasContext2D {
  fillStyle: unknown = "#000";
  font = "";
  lineWidth = 1;
  operations: CanvasOperation[] = [];
  strokeStyle: unknown = "#000";
  textAlign: GridCanvasTextAlign = "left";
  textBaseline: GridCanvasTextBaseline = "alphabetic";

  arc(): void {}

  beginPath(): void {
    this.operations.push({ type: "beginPath" });
  }

  clearRect(x: number, y: number, width: number, height: number): void {
    this.operations.push({ type: "clearRect", height, width, x, y });
  }

  clip(): void {
    this.operations.push({ type: "clip" });
  }

  closePath(): void {}

  drawImage(
    _image: unknown,
    x: number,
    y: number,
    width?: number,
    height?: number,
  ): void {
    this.operations.push({ type: "drawImage", height, width, x, y });
  }

  fill(): void {}

  fillRect(x: number, y: number, width: number, height: number): void {
    this.operations.push({ type: "fillRect", fillStyle: this.fillStyle, height, width, x, y });
  }

  fillText(text: string, x: number, y: number): void {
    this.operations.push({ type: "fillText", fillStyle: this.fillStyle, text, x, y });
  }

  lineTo(): void {}

  measureText(text: string): GridCanvasTextMetrics {
    return { width: text.length * 8 };
  }

  moveTo(): void {}

  quadraticCurveTo(): void {}

  rect(x: number, y: number, width: number, height: number): void {
    this.operations.push({ type: "rect", height, width, x, y });
  }

  restore(): void {
    this.operations.push({ type: "restore" });
  }

  save(): void {
    this.operations.push({ type: "save" });
  }

  setLineDash(): void {}

  setTransform(a: number, _b: number, _c: number, d: number): void {
    this.operations.push({ type: "setTransform", a, d });
  }

  stroke(): void {}

  translate(x: number, y: number): void {
    this.operations.push({ type: "translate", x, y });
  }
}

// Record active clip paths in their operation coordinates, preserving disjoint unions.
function getClipPathsAtText(operations: readonly CanvasOperation[]) {
  type RectOperation = Extract<CanvasOperation, { type: "rect" }>;
  let clips: RectOperation[][] = [];
  let path: RectOperation[] = [];
  const stack: RectOperation[][][] = [];
  const result: RectOperation[][][] = [];
  for (const operation of operations) {
    if (operation.type === "save") stack.push(clips.slice());
    if (operation.type === "restore") clips = stack.pop()!;
    if (operation.type === "beginPath") path = [];
    if (operation.type === "rect") path.push(operation);
    if (operation.type === "clip") clips = [...clips, path.slice()];
    if (operation.type === "fillText") result.push(clips.slice());
  }
  return result;
}
