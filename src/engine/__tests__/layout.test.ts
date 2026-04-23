import { describe, expect, it } from "vitest";
import {
  buildGridLayoutMetrics,
  expandLayoutRect,
  getBorderEdgeLayoutRect,
  getBoundsLayoutRect,
  getBoundsSideLayoutRect,
  getCellAtSheetPoint,
  getCellLayoutRect,
} from "../layout";

describe("grid layout metrics", () => {
  it("builds cell and range rects from row and column boundaries", () => {
    const layout = buildGridLayoutMetrics({
      rows: 3,
      cols: 3,
      columnWidths: { 1: 140 },
      rowHeights: { 0: 30, 2: 40 },
      defaultColumnWidth: 100,
      defaultRowHeight: 24,
    });

    expect(layout.columnBoundaries).toEqual([0, 100, 240, 340]);
    expect(layout.rowBoundaries).toEqual([0, 30, 54, 94]);
    expect(layout.width).toBe(340);
    expect(layout.height).toBe(94);
    expect(getCellLayoutRect(layout, { row: 1, col: 1 })).toEqual({
      left: 100,
      top: 30,
      width: 140,
      height: 24,
    });
    expect(getBoundsLayoutRect(layout, {
      topLeft: { row: 0, col: 1 },
      bottomRight: { row: 2, col: 2 },
    })).toEqual({
      left: 100,
      top: 0,
      width: 240,
      height: 94,
    });
  });

  it("maps sheet-local points to cells and clamps drag targets to the grid edges", () => {
    const layout = buildGridLayoutMetrics({
      rows: 2,
      cols: 2,
      defaultColumnWidth: 100,
      defaultRowHeight: 24,
    });

    expect(getCellAtSheetPoint(layout, 0, 0)).toEqual({ row: 0, col: 0 });
    expect(getCellAtSheetPoint(layout, 100, 24)).toEqual({ row: 1, col: 1 });
    expect(getCellAtSheetPoint(layout, 199, 47)).toEqual({ row: 1, col: 1 });
    expect(getCellAtSheetPoint(layout, -1, 8)).toBeNull();
    expect(getCellAtSheetPoint(layout, -1, 8, true)).toEqual({ row: 0, col: 0 });
    expect(getCellAtSheetPoint(layout, 260, 80, true)).toEqual({ row: 1, col: 1 });
  });

  it("collapses hidden rows and columns while keeping visible coordinates addressable", () => {
    const layout = buildGridLayoutMetrics({
      rows: 4,
      cols: 4,
      columnWidths: { 0: 80, 1: 120, 2: 90 },
      rowHeights: { 0: 30, 1: 40, 2: 50 },
      hiddenColumns: { 1: true },
      hiddenRows: { 0: true, 2: true },
      defaultColumnWidth: 100,
      defaultRowHeight: 24,
    });

    expect(layout.columnBoundaries).toEqual([0, 80, 80, 170, 270]);
    expect(layout.rowBoundaries).toEqual([0, 0, 40, 40, 64]);
    expect(layout.width).toBe(270);
    expect(layout.height).toBe(64);
    expect(getCellLayoutRect(layout, { row: 1, col: 2 })).toEqual({
      left: 80,
      top: 0,
      width: 90,
      height: 40,
    });
    expect(getCellAtSheetPoint(layout, 81, 1)).toEqual({ row: 1, col: 2 });
  });

  it("computes centered rects for border edge segments", () => {
    const layout = buildGridLayoutMetrics({
      rows: 2,
      cols: 2,
      defaultColumnWidth: 100,
      defaultRowHeight: 24,
    });

    expect(getBorderEdgeLayoutRect(layout, {
      axis: "horizontal",
      line: 0,
      offset: 0,
    }, 3)).toEqual({
      left: 0,
      top: -1.5,
      width: 100,
      height: 3,
    });

    expect(getBorderEdgeLayoutRect(layout, {
      axis: "vertical",
      line: 0,
      offset: 0,
    }, 3)).toEqual({
      left: -1.5,
      top: 0,
      width: 3,
      height: 24,
    });
  });

  it("builds shared side rects and frame rects for overlay strokes", () => {
    const layout = buildGridLayoutMetrics({
      rows: 2,
      cols: 2,
      defaultColumnWidth: 100,
      defaultRowHeight: 24,
    });

    expect(getBoundsSideLayoutRect(layout, {
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 1, col: 1 },
    }, "bottom", 1)).toEqual({
      left: 0,
      top: 47.5,
      width: 200,
      height: 1,
    });

    expect(expandLayoutRect({
      left: 0,
      top: 0,
      width: 100,
      height: 24,
    }, 0.5)).toEqual({
      left: -0.5,
      top: -0.5,
      width: 101,
      height: 25,
    });
  });
});
