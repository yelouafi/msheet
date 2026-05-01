import { describe, expect, it } from "vitest";
import {
  createBorderEdgeKey,
  getBorderEdgeOwnerForSide,
  getBorderEdgeRefsForSide,
  getBorderSidesForPreset,
  getOwnerCellForBorderEdge,
  hasBorderEdgesInBounds,
  isBorderEdgeInsideMergedRegion,
  normalizeBorderEdge,
  parseBorderEdgeKey,
  translateBorderEdgeKey,
  withBorderEdgeContribution,
} from "../borders";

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

describe("border edge range helpers", () => {
  it("enumerates edge refs for the requested side", () => {
    const bounds = {
      topLeft: { row: 2, col: 3 },
      bottomRight: { row: 3, col: 5 },
    };

    expect(getBorderEdgeRefsForSide("top", bounds)).toEqual([
      { axis: "horizontal", line: 2, offset: 3 },
      { axis: "horizontal", line: 2, offset: 4 },
      { axis: "horizontal", line: 2, offset: 5 },
    ]);
    expect(getBorderEdgeRefsForSide("right", bounds)).toEqual([
      { axis: "vertical", line: 6, offset: 2 },
      { axis: "vertical", line: 6, offset: 3 },
    ]);
  });

  it("translates edge keys and detects occupied bounds", () => {
    const translated = translateBorderEdgeKey("h:1:2", 3, 4);
    expect(translated).toBe("h:4:6");

    const edge = withBorderEdgeContribution(
      undefined,
      "start",
      { color: "#111827", width: 1, lineStyle: "solid" },
      8,
    );

    expect(hasBorderEdgesInBounds({ [translated!]: edge! }, {
      topLeft: { row: 4, col: 6 },
      bottomRight: { row: 4, col: 6 },
    })).toBe(true);
    expect(hasBorderEdgesInBounds({ [translated!]: edge! }, {
      topLeft: { row: 5, col: 6 },
      bottomRight: { row: 5, col: 6 },
    })).toBe(false);
  });

  it("derives preset sides relative to the full selection", () => {
    const selection = {
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 2, col: 2 },
    };

    expect(getBorderSidesForPreset("outer", {
      topLeft: { row: 0, col: 1 },
      bottomRight: { row: 0, col: 1 },
    }, selection)).toEqual(["top"]);

    expect(getBorderSidesForPreset("inner", {
      topLeft: { row: 1, col: 1 },
      bottomRight: { row: 1, col: 1 },
    }, selection)).toEqual(["top", "right", "bottom", "left"]);

    expect(getBorderSidesForPreset("vertical", {
      topLeft: { row: 1, col: 1 },
      bottomRight: { row: 1, col: 1 },
    }, selection)).toEqual(["right", "left"]);
  });
});
