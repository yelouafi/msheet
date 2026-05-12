import { MIN_ROW_HEIGHT } from "@msheet/core/spreadsheet-defaults";
import { describe, expect, it } from "vitest";
import {
  MIN_COL_WIDTH,
  clampGridResizeSize,
  createAutoExpandedRowKey,
  createGridResizeSession,
  getGridResizeClientPos,
  getGridResizeCursor,
  updateGridResizeSession,
} from "../grid-resize-model";

describe("grid resize model", () => {
  it("clamps resized dimensions to the axis minimum", () => {
    expect(clampGridResizeSize("column", 12.4)).toBe(MIN_COL_WIDTH);
    expect(clampGridResizeSize("row", MIN_ROW_HEIGHT - 4)).toBe(MIN_ROW_HEIGHT);
    expect(clampGridResizeSize("column", 120.6)).toBe(121);
    expect(clampGridResizeSize("row", 42.2)).toBe(42);
  });

  it("tracks drag preview position after clamping", () => {
    const session = createGridResizeSession("row", 4, [2, 3, 4], 100, 24);

    expect(updateGridResizeSession(session, 118)).toEqual({
      axis: "row",
      currentClientPos: 118,
      size: 42,
    });
    expect(session.currentSize).toBe(42);

    expect(updateGridResizeSession(session, 0)).toEqual({
      axis: "row",
      currentClientPos: 100 + (MIN_ROW_HEIGHT - 24),
      size: MIN_ROW_HEIGHT,
    });
    expect(session.currentSize).toBe(MIN_ROW_HEIGHT);
  });

  it("maps axis-specific browser details", () => {
    expect(createAutoExpandedRowKey("sheet-1", 8)).toBe("sheet-1:8");
    expect(getGridResizeCursor("column")).toBe("col-resize");
    expect(getGridResizeCursor("row")).toBe("row-resize");
    expect(getGridResizeClientPos("column", { clientX: 11, clientY: 22 })).toBe(11);
    expect(getGridResizeClientPos("row", { clientX: 11, clientY: 22 })).toBe(22);
  });
});
