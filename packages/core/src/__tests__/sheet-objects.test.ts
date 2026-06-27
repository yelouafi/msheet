import { describe, expect, it } from "vitest";
import { normalizeSheetObjectAnchor } from "../sheet-objects";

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
});
