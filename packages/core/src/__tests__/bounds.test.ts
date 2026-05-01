import { describe, expect, it } from "vitest";
import {
  areBoundsEqual,
  boundsToRegion,
  cellBounds,
  doBoundsIntersect,
  isBoundsContained,
  isCoordInBounds,
  isSingleCellBounds,
  iterateBounds,
  normalizeBounds,
  unionBounds,
  type RectBounds,
} from "../bounds";

describe("bounds", () => {
  it("normalizes selection-like ranges", () => {
    expect(
      normalizeBounds({
        start: { row: 4, col: 3 },
        end: { row: 1, col: 5 },
      }),
    ).toEqual({
      topLeft: { row: 1, col: 3 },
      bottomRight: { row: 4, col: 5 },
    });
  });

  it("converts between cell, bounds, and region shapes", () => {
    const coord = { row: 2, col: 7 };
    const bounds = cellBounds(coord);

    expect(bounds).toEqual({
      topLeft: coord,
      bottomRight: coord,
    });
    expect(bounds.topLeft).not.toBe(coord);
    expect(boundsToRegion(bounds)).toEqual({
      start: coord,
      end: coord,
    });
  });

  it("compares, contains, and intersects bounds", () => {
    const full: RectBounds = {
      topLeft: { row: 1, col: 1 },
      bottomRight: { row: 4, col: 4 },
    };
    const inner: RectBounds = {
      topLeft: { row: 2, col: 2 },
      bottomRight: { row: 3, col: 3 },
    };
    const disjoint: RectBounds = {
      topLeft: { row: 5, col: 1 },
      bottomRight: { row: 6, col: 2 },
    };

    expect(areBoundsEqual(full, normalizeBounds(full))).toBe(true);
    expect(isSingleCellBounds(inner)).toBe(false);
    expect(isCoordInBounds(full, { row: 4, col: 4 })).toBe(true);
    expect(isBoundsContained(full, inner)).toBe(true);
    expect(doBoundsIntersect(full, inner)).toBe(true);
    expect(doBoundsIntersect(full, disjoint)).toBe(false);
  });

  it("unions and iterates bounds in row-major order", () => {
    const union = unionBounds(
      {
        topLeft: { row: 2, col: 1 },
        bottomRight: { row: 3, col: 2 },
      },
      {
        topLeft: { row: 1, col: 2 },
        bottomRight: { row: 2, col: 4 },
      },
    );

    expect(union).toEqual({
      topLeft: { row: 1, col: 1 },
      bottomRight: { row: 3, col: 4 },
    });
    expect([...iterateBounds({
      topLeft: { row: 0, col: 1 },
      bottomRight: { row: 1, col: 2 },
    })]).toEqual([
      { row: 0, col: 1 },
      { row: 0, col: 2 },
      { row: 1, col: 1 },
      { row: 1, col: 2 },
    ]);
  });
});
