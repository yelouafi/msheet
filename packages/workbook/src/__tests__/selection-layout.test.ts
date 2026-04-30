import { describe, expect, it } from "vitest";
import { cellKey } from "@msheet/core/cell-address";
import type { SelectionState, Worksheet } from "@msheet/core/types";
import {
  buildGridLayoutMetrics,
  getRangeEdgeMask,
  getRangeFrameLayoutRect,
  getRangeLayoutRect,
  getSelectionEdgeMask,
  getSelectionFrameLayoutRects,
  getSelectionPrimaryRangeBounds,
  getSelectionRangeLayoutRects,
  isBoundsInRange,
  isBoundsInSelection,
  SELECTION_EDGE_RIGHT,
  SELECTION_EDGE_TOP,
  SELECTION_IN_RANGE,
} from "../layout";
import { getMergeBounds } from "../merge-model";

function createSheet(): Worksheet {
  return {
    id: "sheet-1",
    name: "Sheet1",
    cells: {},
    borderEdges: {},
    merges: {},
    columnWidths: {},
    rowHeights: {},
  };
}

describe("selection layout primitives", () => {
  it("normalizes selection ranges into layout rects and frame rects", () => {
    const layout = buildGridLayoutMetrics({
      rows: 4,
      cols: 4,
      columnWidths: { 1: 140 },
      rowHeights: { 1: 30 },
      defaultColumnWidth: 100,
      defaultRowHeight: 24,
    });

    expect(getRangeLayoutRect(layout, {
      start: { row: 2, col: 1 },
      end: { row: 1, col: 0 },
    })).toEqual({
      left: 0,
      top: 24,
      width: 240,
      height: 54,
    });

    expect(getRangeFrameLayoutRect(layout, {
      start: { row: 2, col: 1 },
      end: { row: 1, col: 0 },
    }, 1)).toEqual({
      left: -0.5,
      top: 23.5,
      width: 241,
      height: 55,
    });
  });

  it("returns primary selection bounds and rects for multi-range selections", () => {
    const layout = buildGridLayoutMetrics({
      rows: 4,
      cols: 4,
      defaultColumnWidth: 100,
      defaultRowHeight: 24,
    });
    const selection: SelectionState = {
      activeCell: { row: 2, col: 2 },
      ranges: [
        { start: { row: 0, col: 0 }, end: { row: 0, col: 0 } },
        { start: { row: 2, col: 3 }, end: { row: 1, col: 1 } },
      ],
    };

    expect(getSelectionPrimaryRangeBounds(selection)).toEqual({
      topLeft: { row: 1, col: 1 },
      bottomRight: { row: 2, col: 3 },
    });
    expect(getSelectionRangeLayoutRects(layout, selection)).toEqual([
      { left: 0, top: 0, width: 100, height: 24 },
      { left: 100, top: 24, width: 300, height: 48 },
    ]);
    expect(getSelectionFrameLayoutRects(layout, selection, 1)).toEqual([
      { left: -0.5, top: -0.5, width: 101, height: 25 },
      { left: 99.5, top: 23.5, width: 301, height: 49 },
    ]);
  });

  it("treats merged bounds as selected only when the whole region is contained", () => {
    const sheet = createSheet();
    sheet.merges[cellKey(1, 1)] = {
      start: { row: 1, col: 1 },
      end: { row: 1, col: 2 },
    };

    const mergedBounds = getMergeBounds(sheet, { row: 1, col: 2 });

    expect(isBoundsInRange(mergedBounds, {
      start: { row: 1, col: 1 },
      end: { row: 1, col: 1 },
    })).toBe(false);

    expect(isBoundsInRange(mergedBounds, {
      start: { row: 1, col: 1 },
      end: { row: 1, col: 2 },
    })).toBe(true);
  });

  it("computes edge masks for merged bounds against the primary selection range", () => {
    const sheet = createSheet();
    sheet.merges[cellKey(0, 1)] = {
      start: { row: 0, col: 1 },
      end: { row: 1, col: 2 },
    };

    const mergedBounds = getMergeBounds(sheet, { row: 1, col: 2 });
    const selection: SelectionState = {
      activeCell: { row: 0, col: 0 },
      ranges: [
        { start: { row: 0, col: 0 }, end: { row: 2, col: 2 } },
      ],
    };

    expect(getRangeEdgeMask(mergedBounds, selection.ranges[0])).toBe(
      SELECTION_IN_RANGE | SELECTION_EDGE_TOP | SELECTION_EDGE_RIGHT,
    );
    expect(getSelectionEdgeMask(mergedBounds, selection)).toBe(
      SELECTION_IN_RANGE | SELECTION_EDGE_TOP | SELECTION_EDGE_RIGHT,
    );
    expect(isBoundsInSelection(mergedBounds, selection)).toBe(true);
  });
});
