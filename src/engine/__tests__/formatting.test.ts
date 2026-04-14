import { describe, expect, it } from "vitest";
import {
  createBorderEdgeKey,
  isBorderEdgeInsideMergedRegion,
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
