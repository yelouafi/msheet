import { describe, expect, it } from "vitest";
import {
  getFreezePaneMetrics,
  getPaneAdjustedAxisPosition,
  getPaneAdjustedRect,
  getSheetPointFromSurfacePoint,
} from "../freeze-pane-layout";
import { buildSheetLayoutMetrics } from "../layout/sheet-layout";
import {
  DEFAULT_COL_WIDTH,
  DEFAULT_ROW_HEIGHT,
} from "../spreadsheet-ui-session";

describe("sheet layout", () => {
  it("builds layout metrics with custom sizes and hidden or filtered rows", () => {
    const layout = buildSheetLayoutMetrics(4, 3, {
      columnWidths: { 1: 150 },
      rowHeights: { 2: 40 },
      hiddenColumns: { 2: true },
      hiddenRows: { 1: true },
      filteredRows: { 3: true },
    });

    expect(layout.columnBoundaries).toEqual([
      0,
      DEFAULT_COL_WIDTH,
      DEFAULT_COL_WIDTH + 150,
      DEFAULT_COL_WIDTH + 150,
    ]);
    expect(layout.rowBoundaries).toEqual([
      0,
      DEFAULT_ROW_HEIGHT,
      DEFAULT_ROW_HEIGHT,
      DEFAULT_ROW_HEIGHT + 40,
      DEFAULT_ROW_HEIGHT + 40,
    ]);
    expect(layout.width).toBe(DEFAULT_COL_WIDTH + 150);
    expect(layout.height).toBe(DEFAULT_ROW_HEIGHT + 40);
  });

  it("falls back to default dimensions without a sheet", () => {
    const layout = buildSheetLayoutMetrics(2, 2, null);

    expect(layout.columnBoundaries).toEqual([0, DEFAULT_COL_WIDTH, DEFAULT_COL_WIDTH * 2]);
    expect(layout.rowBoundaries).toEqual([0, DEFAULT_ROW_HEIGHT, DEFAULT_ROW_HEIGHT * 2]);
    expect(layout.width).toBe(DEFAULT_COL_WIDTH * 2);
    expect(layout.height).toBe(DEFAULT_ROW_HEIGHT * 2);
  });

  it("maps freeze pane screen coordinates back to sheet coordinates", () => {
    const layout = buildSheetLayoutMetrics(10, 10, null);
    const freeze = getFreezePaneMetrics(layout, {
      frozenRows: 1,
      frozenColumns: 1,
    });
    const viewport = {
      scrollLeft: DEFAULT_COL_WIDTH * 4,
      scrollTop: DEFAULT_ROW_HEIGHT * 6,
    };

    expect(getSheetPointFromSurfacePoint(12, 10, viewport, freeze)).toEqual({
      x: 12,
      y: 10,
    });
    expect(getSheetPointFromSurfacePoint(DEFAULT_COL_WIDTH + 12, DEFAULT_ROW_HEIGHT + 10, viewport, freeze)).toEqual({
      x: (DEFAULT_COL_WIDTH * 5) + 12,
      y: (DEFAULT_ROW_HEIGHT * 7) + 10,
    });
  });

  it("keeps frozen rects viewport-anchored while body rects stay in sheet coordinates", () => {
    const layout = buildSheetLayoutMetrics(10, 10, null);
    const freeze = getFreezePaneMetrics(layout, {
      frozenRows: 1,
      frozenColumns: 1,
    });
    const viewport = {
      scrollLeft: DEFAULT_COL_WIDTH * 3,
      scrollTop: DEFAULT_ROW_HEIGHT * 4,
    };

    expect(getPaneAdjustedRect({
      left: 0,
      top: 0,
      width: DEFAULT_COL_WIDTH,
      height: DEFAULT_ROW_HEIGHT,
    }, viewport, freeze)).toMatchObject({
      left: DEFAULT_COL_WIDTH * 3,
      top: DEFAULT_ROW_HEIGHT * 4,
    });
    expect(getPaneAdjustedRect({
      left: DEFAULT_COL_WIDTH * 5,
      top: DEFAULT_ROW_HEIGHT * 7,
      width: DEFAULT_COL_WIDTH,
      height: DEFAULT_ROW_HEIGHT,
    }, viewport, freeze)).toMatchObject({
      left: DEFAULT_COL_WIDTH * 5,
      top: DEFAULT_ROW_HEIGHT * 7,
    });
  });

  it("keeps frozen axis positions viewport-anchored while body positions stay in sheet coordinates", () => {
    expect(getPaneAdjustedAxisPosition(0, DEFAULT_COL_WIDTH * 3, DEFAULT_COL_WIDTH)).toBe(DEFAULT_COL_WIDTH * 3);
    expect(getPaneAdjustedAxisPosition(DEFAULT_COL_WIDTH * 2, DEFAULT_COL_WIDTH * 3, DEFAULT_COL_WIDTH)).toBe(
      DEFAULT_COL_WIDTH * 2,
    );
  });

  it("keeps negative stroke rects scrollable when no panes are frozen", () => {
    const viewport = {
      scrollLeft: DEFAULT_COL_WIDTH,
      scrollTop: DEFAULT_ROW_HEIGHT,
    };
    const freeze = {
      width: 0,
      height: 0,
    };

    expect(getPaneAdjustedRect({
      left: -1,
      top: -1,
      width: 2,
      height: 2,
    }, viewport, freeze)).toMatchObject({
      left: -1,
      top: -1,
    });
  });

  it("treats centered boundary strokes as part of the scrolled pane", () => {
    const viewport = {
      scrollLeft: DEFAULT_COL_WIDTH * 3,
      scrollTop: DEFAULT_ROW_HEIGHT * 4,
    };
    const freeze = {
      width: DEFAULT_COL_WIDTH,
      height: DEFAULT_ROW_HEIGHT,
    };

    expect(getPaneAdjustedRect({
      left: DEFAULT_COL_WIDTH - 1,
      top: DEFAULT_ROW_HEIGHT - 1,
      width: 2,
      height: 2,
    }, viewport, freeze)).toMatchObject({
      left: DEFAULT_COL_WIDTH - 1,
      top: DEFAULT_ROW_HEIGHT - 1,
    });
  });
});
