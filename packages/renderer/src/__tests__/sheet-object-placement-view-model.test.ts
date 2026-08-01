import { buildGridLayoutMetrics, getCellLayoutRect } from "@msheet/grid-layout";
import type { SheetObject } from "@msheet/core/types";
import { describe, expect, it } from "vitest";
import { withGridSuggestedSheetObjectPlacement } from "../sheet-object-placement-view-model";

const layout = buildGridLayoutMetrics({
  cols: 20,
  defaultColumnWidth: 100,
  defaultRowHeight: 30,
  rows: 40,
});

describe("sheet object placement view model", () => {
  it("owns default object dimensions", () => {
    expect(withGridSuggestedSheetObjectPlacement({
      fieldId: "region",
      kind: "createPivotSlicer",
      pivotTableId: "pivot-1",
      preferredCell: { row: 2, col: 3 },
    }, layout, [])).toMatchObject({
      anchor: {
        cell: { row: 2, col: 3 },
        height: 280,
        offsetX: 16,
        offsetY: 0,
        width: 220,
      },
    });
    expect(withGridSuggestedSheetObjectPlacement({
      kind: "createPivotChart",
      pivotTableId: "pivot-1",
      preferredCell: { row: 2, col: 3 },
    }, layout, [])).toMatchObject({
      anchor: { height: 340, width: 520 },
    });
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
    const placed = withGridSuggestedSheetObjectPlacement({
      fieldId: "date",
      kind: "createPivotTimeline",
      pivotTableId: "pivot-1",
      preferredCell: { row: 2, col: 3 },
    }, layout, [existing]);
    if (placed.kind !== "createPivotTimeline" || !placed.anchor) {
      throw new Error("Expected placed timeline command.");
    }
    const cellRect = getCellLayoutRect(layout, placed.anchor.cell)!;
    const placedTop = cellRect.top + (placed.anchor.offsetY ?? 0);
    expect(placed.anchor).toMatchObject({ height: 190, width: 420 });
    expect(placedTop).toBeGreaterThanOrEqual(2 * 30 + 280 + 16);
  });
});
