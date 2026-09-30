import { buildGridLayoutMetrics, getCellLayoutRect } from "@msheet/grid-layout";
import type { SheetObject } from "@msheet/core/types";
import { describe, expect, it } from "vitest";
import { createGridSuggestedObjectAnchor } from "../sheet-object-placement-view-model";

const layout = buildGridLayoutMetrics({
  cols: 20,
  defaultColumnWidth: 100,
  defaultRowHeight: 30,
  rows: 40,
});

describe("sheet object placement view model", () => {
  it("uses supplied dimensions and renderer-owned placement offsets", () => {
    expect(createGridSuggestedObjectAnchor(layout, [], {row: 2, col: 3}, {height: 280, width: 220}))
      .toEqual({cell: {row: 2, col: 3}, height: 280, width: 220, offsetX: 16, offsetY: 12});
    expect(createGridSuggestedObjectAnchor(layout, [], {row: 2, col: 3}, {height: 340, width: 520}))
      .toMatchObject({height: 340, width: 520});
  });

  it("cascades new objects below collisions", () => {
    const existing: SheetObject = {
      anchor: {
        cell: { row: 2, col: 3 },
        height: 280,
        offsetX: 16,
        offsetY: 0,
        width: 220,
      },
      id: "slicer-1",
      kind: "slicer",
      name: "Region",
      sheetId: "sheet-1",
      slicer: {
        fieldId: "region",
        pivotTableIds: ["pivot-1"],
        sourceId: "source-1",
      },
      zIndex: 1,
    };
    const anchor = createGridSuggestedObjectAnchor(layout, [existing], {row: 2, col: 3}, {height: 190, width: 420});
    if (!anchor) throw new Error("Expected placed timeline anchor.");
    const cellRect = getCellLayoutRect(layout, anchor.cell)!;
    const placedTop = cellRect.top + (anchor.offsetY ?? 0);
    expect(anchor).toMatchObject({ height: 190, width: 420 });
    expect(placedTop).toBeGreaterThanOrEqual(2 * 30 + 280 + 16);
  });

  it("fits objects inserted at the final cell within sheet bounds", () => {
    const smallLayout = buildGridLayoutMetrics({
      cols: 2,
      defaultColumnWidth: 100,
      defaultRowHeight: 30,
      rows: 5,
    });
    const anchor = createGridSuggestedObjectAnchor(smallLayout, [], {row: 4, col: 1}, {height: 340, width: 520});
    if (!anchor) throw new Error("Expected current chart placement.");
    if (
      anchor.height === undefined
      || anchor.offsetX === undefined
      || anchor.offsetY === undefined
      || anchor.width === undefined
    ) {
      throw new Error("Expected complete chart placement.");
    }
    const cellRect = getCellLayoutRect(smallLayout, anchor.cell)!;
    const right = cellRect.left + anchor.offsetX + anchor.width;
    const bottom = cellRect.top + anchor.offsetY + anchor.height;

    expect(anchor).toMatchObject({ height: 150, width: 200 });
    expect(right).toBeLessThanOrEqual(smallLayout.width);
    expect(bottom).toBeLessThanOrEqual(smallLayout.height);
  });

  it("wraps around collisions when a vertical cascade reaches the sheet edge", () => {
    const boundedLayout = buildGridLayoutMetrics({
      cols: 5,
      defaultColumnWidth: 100,
      defaultRowHeight: 30,
      rows: 20,
    });
    const existing = [0, 296].map((top, index): SheetObject => ({
      anchor: {
        cell: { row: Math.floor(top / 30), col: 0 },
        height: 280,
        offsetX: 16,
        offsetY: top % 30,
        width: 220,
      },
      id: `slicer-${index + 1}`,
      kind: "slicer",
      name: `Region ${index + 1}`,
      sheetId: "sheet-1",
      slicer: {
        fieldId: "region",
        pivotTableIds: ["pivot-1"],
        sourceId: "source-1",
      },
      zIndex: index + 1,
    }));
    const anchor = createGridSuggestedObjectAnchor(boundedLayout, existing, {row: 0, col: 0}, {height: 280, width: 220});
    if (!anchor) throw new Error("Expected placed slicer anchor.");
    if (
      anchor.height === undefined
      || anchor.offsetX === undefined
      || anchor.offsetY === undefined
      || anchor.width === undefined
    ) {
      throw new Error("Expected complete slicer placement.");
    }
    const cellRect = getCellLayoutRect(boundedLayout, anchor.cell)!;
    const rect = {
      height: anchor.height,
      left: cellRect.left + anchor.offsetX,
      top: cellRect.top + anchor.offsetY,
      width: anchor.width,
    };

    expect(rect.left).toBeGreaterThan(236);
    expect(rect.left + rect.width).toBeLessThanOrEqual(boundedLayout.width);
    expect(rect.top + rect.height).toBeLessThanOrEqual(boundedLayout.height);
  });
});
