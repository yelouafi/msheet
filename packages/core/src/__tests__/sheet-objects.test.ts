import { describe, expect, it } from "vitest";
import { cloneSheetObject, normalizeSheetObjectAnchor } from "../sheet-objects";

describe("sheet objects", () => {
  it("allows negative offsets for free-floating object anchors", () => {
    expect(normalizeSheetObjectAnchor({
      cell: { row: 2, col: 1 },
      height: 120,
      offsetX: -48,
      offsetY: -6,
      width: 220,
    })).toEqual({
      cell: { row: 2, col: 1 },
      height: 120,
      offsetX: -48,
      offsetY: -6,
      width: 220,
    });
  });

  it("deep-clones durable Pivot slicer connections and member selection", () => {
    const source = {
      id: "sheet-object-1",
      kind: "slicer" as const,
      name: "Region",
      sheetId: "sheet-1",
      anchor: {
        cell: { row: 1, col: 2 },
        offsetX: 4,
        offsetY: 8,
        width: 220,
        height: 280,
      },
      zIndex: 1,
      slicer: {
        sourceId: "source-1",
        fieldId: "region",
        presentation: "timeline" as const,
        timelineLevel: "quarter" as const,
        pivotTableIds: ["pivot-table-1"],
        selectedMemberKeys: ["string:4:East"],
      },
    };

    const cloned = cloneSheetObject(source);
    source.slicer.pivotTableIds.push("pivot-table-2");
    source.slicer.selectedMemberKeys.push("string:4:West");

    expect(cloned).toEqual({
      ...source,
      slicer: {
        ...source.slicer,
        pivotTableIds: ["pivot-table-1"],
        selectedMemberKeys: ["string:4:East"],
      },
    });
  });
});
