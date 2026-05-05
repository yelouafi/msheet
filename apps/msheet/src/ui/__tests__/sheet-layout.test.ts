import { describe, expect, it } from "vitest";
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
});
