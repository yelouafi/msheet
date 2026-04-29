import { describe, expect, it } from "vitest";
import {
  buildGridLayoutMetrics,
  getVisibleAxisWindow,
  getVisibleGridWindow,
  gridWindowToBounds,
} from "../layout";

describe("window layout primitives", () => {
  it("finds the visible axis range from scroll offset and viewport size", () => {
    expect(getVisibleAxisWindow([0, 100, 240, 340, 430], 110, 170)).toEqual({
      start: 1,
      end: 2,
    });

    expect(getVisibleAxisWindow([0, 100, 240, 340, 430], 110, 170, 70)).toEqual({
      start: 0,
      end: 3,
    });
  });

  it("derives the visible grid window with independent x/y overscan", () => {
    const layout = buildGridLayoutMetrics({
      rows: 5,
      cols: 5,
      columnWidths: { 1: 140, 3: 120 },
      rowHeights: { 2: 40 },
      defaultColumnWidth: 100,
      defaultRowHeight: 24,
    });

    expect(getVisibleGridWindow(layout, {
      left: 105,
      top: 20,
      width: 180,
      height: 40,
    }, { x: 70, y: 10 })).toEqual({
      rowStart: 0,
      rowEnd: 2,
      colStart: 0,
      colEnd: 3,
    });
  });

  it("converts a visible grid window into rectangular bounds", () => {
    expect(gridWindowToBounds({
      rowStart: 3,
      rowEnd: 7,
      colStart: 2,
      colEnd: 4,
    })).toEqual({
      topLeft: { row: 3, col: 2 },
      bottomRight: { row: 7, col: 4 },
    });
  });
});
