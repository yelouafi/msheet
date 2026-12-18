import { describe, expect, it } from "vitest";
import { buildGridLayoutMetrics, type GridWindow } from "@msheet/grid-layout";
import {
  buildCanvasCellModelsForWindow,
  createCanvasCellSourceProvider,
  type CanvasCellSourceReadModel,
} from "../sheet-canvas-cell-model";
import { getCanvasOverflowTextClipRect, getCanvasOverflowTextClipRectForReader } from "../sheet-canvas-overflow-clip";
import { createWorkbookSession } from "@msheet/session";
import { createSheetCanvasPaintCaches, paintSheetCanvas } from "../sheet-canvas";
import { CanvasRasterFake } from "./canvas-raster-fake";
import { createWorkbookGridFrame } from "../workbook-grid-frame";

const layout = buildGridLayoutMetrics({
  cols: 16384, rows: 1, defaultColumnWidth: 50, defaultRowHeight: 24,
});

function buildCells(
  col: number,
  textAlign: "left" | "right" | "center",
  window: GridWindow,
  blockerCols: readonly number[] = [],
) {
  const reads: number[] = [];
  const model: CanvasCellSourceReadModel = {
    bounds: { topLeft: { row: 0, col }, bottomRight: { row: 0, col } },
    cell: { input: "Overflowing heading", value: "Overflowing heading" },
    isActive: false, isEditing: false, isSelected: false,
  };
  const provider = createCanvasCellSourceProvider({
    layout,
    reader: {
      createReadContext: () => undefined,
      getCellReadModels: () => [model],
      getCellReadModel: (_row, neighborCol) => {
        reads.push(neighborCol);
        return {
          ...model,
          bounds: { topLeft: { row: 0, col: neighborCol }, bottomRight: { row: 0, col: neighborCol } },
          cell: { input: blockerCols.includes(neighborCol) ? '=""' : "",
            value: blockerCols.includes(neighborCol) ? "" : null, format: {bold: true} },
        };
      },
    },
    resolveDisplay: cell => ({text: String(cell.cell?.value ?? "")}),
    resolveTextAlign: () => textAlign,
    resolveTextColorOverride: () => null,
    resolveTextClipRect: ({ model: cell, rect, resolveCellReadModel, window: paneWindow }) =>
      getCanvasOverflowTextClipRectForReader({
        bounds: cell.bounds, layout, rect, resolveCellReadModel, window: paneWindow,
        textAlign, wrapStyle: "overflow",
        resolveCellHasContent: neighbor => neighbor.cell?.value != null,
        resolveCellIsMerged: () => false,
      }),
  });
  return { cells: buildCanvasCellModelsForWindow({ ...provider, layout, window }), reads };
}

describe("pane-bounded overflow clipping", () => {
  it.each([
    { textAlign: "left" as const, blocker: -1, clip: { left: 100, width: 200 } },
    { textAlign: "right" as const, blocker: -1, clip: { left: 0, width: 200 } },
    { textAlign: "center" as const, blocker: -1, clip: { left: 0, width: 300 } },
    { textAlign: "left" as const, blocker: 4, clip: { left: 100, width: 100 } },
    { textAlign: "right" as const, blocker: 2, clip: { left: 100, width: 100 } },
  ])("examines the nearest positive-width $textAlign neighbours while respecting zero-width blocker $blocker", ({ textAlign, blocker, clip }) => {
    expect(getCanvasOverflowTextClipRect({
      bounds: { topLeft: { row: 0, col: 3 }, bottomRight: { row: 0, col: 3 } },
      layout: { columnBoundaries: [0, 100, 100, 100, 200, 200, 200, 300], rowBoundaries: [0, 24], width: 300, height: 24 },
      rect: { left: 100, width: 100 },
      window: { rowStart: 0, rowEnd: 0, colStart: 3, colEnd: 3 },
      textAlign, wrapStyle: "overflow",
      resolveCell: (_row, col) => ({
        isMerged: false, hasContent: col === blocker,
      }),
    })).toEqual(clip);
  });

  it("stops at the sheet edges when every neighbour has zero width", () => {
    expect(getCanvasOverflowTextClipRect({
      bounds: { topLeft: { row: 0, col: 2 }, bottomRight: { row: 0, col: 2 } },
      layout: { columnBoundaries: [0, 0, 0, 100, 100, 100], rowBoundaries: [0, 24], width: 100, height: 24 },
      rect: { left: 0, width: 100 },
      window: { rowStart: 0, rowEnd: 0, colStart: 2, colEnd: 2 },
      textAlign: "center", wrapStyle: "overflow",
      resolveCell: (_row, col) => {
        if (col < 0 || col > 4) throw new Error("Read beyond the sheet edge");
        return { isMerged: false, hasContent: false };
      },
    })).toEqual({ left: 0, width: 100 });
  });

  it("bounds formatted-blank neighbor reads by the window on a 16384-column sheet", () => {
    const { cells, reads } = buildCells(0, "left", {
      rowStart: 0, rowEnd: 0, colStart: 0, colEnd: 7,
    });
    expect(cells).toHaveLength(1);
    expect(reads).toHaveLength(7);
    expect(cells[0].textClipRect).toEqual({ left: 0, width: 400 });
    expect(reads).toEqual([1, 2, 3, 4, 5, 6, 7]);
  });

  it("examines the immediate left neighbor at the window start", () => {
    const { cells, reads } = buildCells(5, "right", {
      rowStart: 0, rowEnd: 0, colStart: 5, colEnd: 8,
    });
    expect(cells).toHaveLength(1);
    expect(cells[0]).toMatchObject({ textAlign: "right", textClipRect: { left: 200, width: 100 } });
    expect(reads).toEqual([4]);
  });

  it("examines a blocking immediate right neighbor at the window end", () => {
    const { cells, reads } = buildCells(5, "left", {
      rowStart: 0, rowEnd: 0, colStart: 2, colEnd: 5,
    }, [6]);
    expect(cells).toHaveLength(1);
    expect(cells[0].textClipRect).toEqual({ left: 250, width: 50 });
    expect(reads).toEqual([6]);
  });

  it("extends through the immediate blank right neighbor at the window end", () => {
    const { cells, reads } = buildCells(5, "left", {
      rowStart: 0, rowEnd: 0, colStart: 2, colEnd: 5,
    });
    expect(cells).toHaveLength(1);
    expect(cells[0].textClipRect).toEqual({ left: 250, width: 100 });
    expect(reads).toEqual([6]);
  });

  it("keeps centered output unchanged when blockers are inside the window", () => {
    const window = { rowStart: 0, rowEnd: 0, colStart: 0, colEnd: 8 };
    const { cells, reads } = buildCells(5, "center", window, [1, 7]);
    expect(cells).toHaveLength(1);
    expect(cells[0]).toMatchObject({
      displayValue: "Overflowing heading", textAlign: "center",
      rect: { left: 250, top: 0, width: 50, height: 24 },
      textClipRect: { left: 100, width: 250 },
    });
    expect(reads).toEqual([6, 7, 4, 3, 2, 1]);
  });

  it("recomputes cached clips when only pane window bounds change", async () => {
    const session = createWorkbookSession({ rows: 1, cols: 20 }, error => { throw error; });
    try {
      expect((await session.execute({ kind: "cells.write", sheetId: "sheet-1",
        writes: [{ row: 0, col: 0, input: "Overflowing heading" }],
      })).status).toBe("committed");
      const snapshot = session.snapshot();
      const viewport = { width: 260, height: 48, scrollLeft: 0, scrollTop: 0 };
      const first = createWorkbookGridFrame(snapshot, viewport, {
        chrome: { rowHeaderWidth: 50, columnHeaderHeight: 24 }, overscan: { x: 0, y: 0 },
      }).frame;
      const second = createWorkbookGridFrame(snapshot, viewport, {
        chrome: { rowHeaderWidth: 50, columnHeaderHeight: 24 }, overscan: { x: 200, y: 0 },
      }).frame;
      expect(first.cellPanes).toHaveLength(1);
      expect(second.cellPanes).toHaveLength(1);
      expect(first.cellPanes[0].cells).toHaveLength(3);
      expect(second.cellPanes[0].cells).toHaveLength(5);
      expect(first.cellPanes[0].cells[0].textClipRect).toEqual({ left: 0, width: 300 });
      expect(second.cellPanes[0].cells[0].textClipRect).toEqual({ left: 0, width: 500 });
      expect(second.cellPanes[0].pane.viewportRect).toEqual(first.cellPanes[0].pane.viewportRect);
      expect(second.cellPanes[0].pane.sheetViewport).toEqual(first.cellPanes[0].pane.sheetViewport);
    } finally { session.dispose(); }
  });

  it("clips a frozen-column cell using its own pane window", async () => {
    const session = createWorkbookSession({ rows: 1, cols: 20 }, error => { throw error; });
    try {
      expect((await session.execute({ kind: "workbook.batch", commands: [
        { kind: "cells.write", sheetId: "sheet-1", writes: [{ row: 0, col: 0, input: "Frozen heading across boundaries" }] },
        { kind: "sheet.setFreeze", sheetId: "sheet-1", rows: 0, cols: 3 },
      ] })).status).toBe("committed");
      const { frame } = createWorkbookGridFrame(session.snapshot(), {
        width: 660, height: 48, scrollLeft: 500, scrollTop: 0,
      }, { chrome: { rowHeaderWidth: 50, columnHeaderHeight: 24 }, overscan: { x: 0, y: 0 } });
      expect(frame.cellPanes).toHaveLength(2);
      const frozen = frame.cellPanes.find(({ pane }) => pane.id === "frozen-columns")!;
      expect(frozen.pane.window).toEqual({ rowStart: 0, rowEnd: 0, colStart: 0, colEnd: 2 });
      expect(frozen.cells).toHaveLength(3);
      expect(frozen.cells[0].textClipRect).toEqual({ left: 0, width: 300 });
      const canvases = frame.cellPanes.map(({pane, cells}) => {
        const canvas = new CanvasRasterFake();
        paintSheetCanvas({canvas, caches: createSheetCanvasPaintCaches(), cells, layout: frame.layout, tables: [],
          viewport: {width: pane.viewportRect.width, height: pane.viewportRect.height,
            scrollLeft: pane.sheetViewport.left, scrollTop: pane.sheetViewport.top}});
        return {id: pane.id, verticals: canvas.paints.filter(p => p.color === "#e5e7eb" && p.width === 1).map(p => p.left)};
      });
      expect(canvases).toEqual([
        {id: "body", verticals: [100, 200, 300, 400]},
        {id: "frozen-columns", verticals: [300]},
      ]);

    } finally { session.dispose(); }
  });
  it("keeps scrolled-pane left overflow out of frozen-pane grid suppression", async () => {
    const session = createWorkbookSession({rows: 1, cols: 20}, error => {throw error;});
    try {
      expect((await session.execute({kind: "workbook.batch", commands: [
        {kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 3, input: "Right aligned heading across frozen columns"}]},
        {kind: "cells.format", sheetId: "sheet-1", writes: [{row: 0, col: 3, format: {align: "right"}}]},
        {kind: "sheet.setFreeze", sheetId: "sheet-1", rows: 0, cols: 3},
      ]})).status).toBe("committed");
      const {frame} = createWorkbookGridFrame(session.snapshot(), {width: 660, height: 48, scrollLeft: 0, scrollTop: 0},
        {chrome: {rowHeaderWidth: 50, columnHeaderHeight: 24}, overscan: {x: 0, y: 0}});
      expect(frame.cellPanes).toHaveLength(2);
      expect(frame.cellPanes[0].cells).toHaveLength(4);
      expect(frame.cellPanes[0].cells[0].textClipRect).toEqual({left: 200, width: 200});
      const frozen = frame.cellPanes[1];
      expect(frozen.cells).toHaveLength(3);
      const canvas = new CanvasRasterFake();
      paintSheetCanvas({canvas, caches: createSheetCanvasPaintCaches(), cells: frozen.cells, layout: frame.layout, tables: [],
        viewport: {width: 300, height: 24, scrollLeft: 0, scrollTop: 0}});
      expect(canvas.paints.filter(p => p.color === "#e5e7eb" && p.width === 1).map(p => p.left)).toEqual([100, 200, 300]);
      expect(canvas.texts).toHaveLength(0);
    } finally {session.dispose();}
  });

  it.each([{rows: 1, height: 24, count: 14}, {rows: 2, height: 48, count: 12}])("leaves a $rows-row merged owner's existing overflow and gridlines unchanged", async ({rows, height, count}) => {
    const session = createWorkbookSession({rows: 3, cols: 5}, error => {throw error;});
    try {
      expect((await session.execute({kind: "workbook.batch", commands: [
        {kind: "cells.merge", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: rows - 1, col: 1}}, mode: "all", coveredContent: "reject"},
        {kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "Merged heading overflows into neighbours"}]},
      ]})).status).toBe("committed");
      const {frame} = createWorkbookGridFrame(session.snapshot(), {width: 550, height: 96, scrollLeft: 0, scrollTop: 0},
        {chrome: {rowHeaderWidth: 50, columnHeaderHeight: 24}, overscan: {x: 0, y: 0}});
      expect(frame.cellPanes).toHaveLength(1);
      const cells = frame.cellPanes[0].cells;
      expect(cells).toHaveLength(count);
      expect(cells[0]).toMatchObject({rect: {left: 0, top: 0, width: 200, height}, textClipRect: {left: 0, width: 500}});
      const canvas = new CanvasRasterFake();
      paintSheetCanvas({canvas, caches: createSheetCanvasPaintCaches(), cells, layout: frame.layout, tables: [],
        viewport: {width: 500, height: 72, scrollLeft: 0, scrollTop: 0}});
      expect(canvas.texts).toHaveLength(1);
      expect(canvas.paints.filter(p => p.color === "#e5e7eb" && p.width === 1 && p.top === 0).map(p => p.left)).toEqual([200, 300, 400, 500]);
    } finally {session.dispose();}
  });

  it("leaves neighbouring grid segments unchanged in both rows of a single-column A1:A2 merged overflow owner", async () => {
    const session = createWorkbookSession({rows: 3, cols: 5}, error => {throw error;});
    try {
      expect((await session.execute({kind: "workbook.batch", commands: [
        {kind: "cells.merge", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 1, col: 0}}, mode: "all", coveredContent: "reject"},
        {kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "Merged heading overflows into neighbours"}]},
      ]})).status).toBe("committed");
      const {frame} = createWorkbookGridFrame(session.snapshot(), {width: 550, height: 96, scrollLeft: 0, scrollTop: 0},
        {chrome: {rowHeaderWidth: 50, columnHeaderHeight: 24}, overscan: {x: 0, y: 0}});
      expect(frame.cellPanes).toHaveLength(1);
      const cells = frame.cellPanes[0].cells;
      expect(cells).toHaveLength(14);
      expect(cells[0]).toMatchObject({bounds: {topLeft: {row: 0, col: 0}, bottomRight: {row: 1, col: 0}},
        rect: {left: 0, top: 0, width: 100, height: 48}, textClipRect: {left: 0, width: 500}});
      const canvas = new CanvasRasterFake();
      paintSheetCanvas({canvas, caches: createSheetCanvasPaintCaches(), cells, layout: frame.layout, tables: [],
        viewport: {width: 500, height: 72, scrollLeft: 0, scrollTop: 0}});
      expect(canvas.texts).toHaveLength(1);
      expect(canvas.paints.filter(p => p.color === "#e5e7eb" && p.width === 1 && p.top === 0).map(p => p.left)).toEqual([100, 200, 300, 400, 500]);
      expect(canvas.paints.filter(p => p.color === "#e5e7eb" && p.width === 1 && p.top === 24).map(p => p.left)).toEqual([200, 300, 400, 500]);
    } finally {session.dispose();}
  });

});
