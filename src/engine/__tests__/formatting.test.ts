import { describe, expect, it } from "vitest";
import {
  createBorderEdgeKey,
  getBorderEdgeOwnerForSide,
  getOwnerCellForBorderEdge,
  isBorderEdgeInsideMergedRegion,
  normalizeBorderEdge,
  parseBorderEdgeKey,
} from "../formatting";

describe("border edge merge visibility", () => {
  it("treats only interior border segments as hidden within a merged region", () => {
    const merges = {
      "0,0": {
        start: { row: 0, col: 0 },
        end: { row: 1, col: 1 },
      },
    };

    expect(isBorderEdgeInsideMergedRegion(
      merges,
      parseBorderEdgeKey(createBorderEdgeKey("horizontal", 1, 0))!,
    )).toBe(true);
    expect(isBorderEdgeInsideMergedRegion(
      merges,
      parseBorderEdgeKey(createBorderEdgeKey("horizontal", 1, 1))!,
    )).toBe(true);
    expect(isBorderEdgeInsideMergedRegion(
      merges,
      parseBorderEdgeKey(createBorderEdgeKey("vertical", 1, 0))!,
    )).toBe(true);
    expect(isBorderEdgeInsideMergedRegion(
      merges,
      parseBorderEdgeKey(createBorderEdgeKey("vertical", 1, 1))!,
    )).toBe(true);

    expect(isBorderEdgeInsideMergedRegion(
      merges,
      parseBorderEdgeKey(createBorderEdgeKey("horizontal", 0, 0))!,
    )).toBe(false);
    expect(isBorderEdgeInsideMergedRegion(
      merges,
      parseBorderEdgeKey(createBorderEdgeKey("horizontal", 2, 1))!,
    )).toBe(false);
    expect(isBorderEdgeInsideMergedRegion(
      merges,
      parseBorderEdgeKey(createBorderEdgeKey("vertical", 0, 0))!,
    )).toBe(false);
    expect(isBorderEdgeInsideMergedRegion(
      merges,
      parseBorderEdgeKey(createBorderEdgeKey("vertical", 2, 1))!,
    )).toBe(false);
  });
});

describe("border ownership helpers", () => {
  it("maps cell sides to seam owners and adjacent owner cells", () => {
    expect(getBorderEdgeOwnerForSide("top")).toBe("end");
    expect(getBorderEdgeOwnerForSide("right")).toBe("start");
    expect(getBorderEdgeOwnerForSide("bottom")).toBe("start");
    expect(getBorderEdgeOwnerForSide("left")).toBe("end");

    expect(getOwnerCellForBorderEdge(
      parseBorderEdgeKey(createBorderEdgeKey("vertical", 3, 4))!,
      "start",
    )).toEqual({ row: 4, col: 2 });
    expect(getOwnerCellForBorderEdge(
      parseBorderEdgeKey(createBorderEdgeKey("vertical", 3, 4))!,
      "end",
    )).toEqual({ row: 4, col: 3 });
    expect(getOwnerCellForBorderEdge(
      parseBorderEdgeKey(createBorderEdgeKey("horizontal", 5, 2))!,
      "start",
    )).toEqual({ row: 4, col: 2 });
    expect(getOwnerCellForBorderEdge(
      parseBorderEdgeKey(createBorderEdgeKey("horizontal", 5, 2))!,
      "end",
    )).toEqual({ row: 5, col: 2 });
  });

  it("normalizes legacy shared seams into both owners", () => {
    const normalized = normalizeBorderEdge({
      color: "#ff0000",
      width: 3,
      lineStyle: "dashed",
    });

    expect(normalized.start).toMatchObject({
      order: 0,
      style: { color: "#ff0000", width: 3, lineStyle: "dashed" },
    });
    expect(normalized.end).toMatchObject({
      order: 0,
      style: { color: "#ff0000", width: 3, lineStyle: "dashed" },
    });
  });
});
