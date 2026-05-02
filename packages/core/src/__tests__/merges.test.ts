import { describe, expect, it } from "vitest";
import { cellKey } from "../cell-address";
import type { Worksheet } from "../types";
import {
  canMergeBounds,
  ensureSheetMerges,
  expandBoundsToMergedRegions,
  findIntersectingMerges,
  getMergeBounds,
  getMergeInfo,
  getMergeTargets,
  resolveMergeAnchor,
} from "../merges";

function worksheet(merges: Worksheet["merges"] = {}): Worksheet {
  return {
    id: "sheet-1",
    name: "Sheet1",
    cells: {},
    borderEdges: {},
    merges,
    columnWidths: {},
    rowHeights: {},
  };
}

describe("merges", () => {
  it("plans merge targets for all, horizontal, and vertical modes", () => {
    const bounds = {
      topLeft: { row: 1, col: 2 },
      bottomRight: { row: 3, col: 4 },
    };

    expect(getMergeTargets(bounds)).toEqual([bounds]);
    expect(getMergeTargets(bounds, "horizontal")).toEqual([
      { topLeft: { row: 1, col: 2 }, bottomRight: { row: 1, col: 4 } },
      { topLeft: { row: 2, col: 2 }, bottomRight: { row: 2, col: 4 } },
      { topLeft: { row: 3, col: 2 }, bottomRight: { row: 3, col: 4 } },
    ]);
    expect(getMergeTargets(bounds, "vertical")).toEqual([
      { topLeft: { row: 1, col: 2 }, bottomRight: { row: 3, col: 2 } },
      { topLeft: { row: 1, col: 3 }, bottomRight: { row: 3, col: 3 } },
      { topLeft: { row: 1, col: 4 }, bottomRight: { row: 3, col: 4 } },
    ]);
    expect(getMergeTargets({ topLeft: { row: 1, col: 1 }, bottomRight: { row: 1, col: 1 } })).toEqual([]);
  });

  it("validates merge requests against existing merge regions", () => {
    const sheet = worksheet({
      [cellKey(1, 1)]: { start: { row: 1, col: 1 }, end: { row: 1, col: 2 } },
    });

    expect(canMergeBounds(sheet, {
      topLeft: { row: 1, col: 1 },
      bottomRight: { row: 1, col: 2 },
    })).toEqual({ ok: true, changed: false });

    expect(canMergeBounds(sheet, {
      topLeft: { row: 1, col: 2 },
      bottomRight: { row: 2, col: 2 },
    })).toEqual({ ok: false, reason: "overlap" });

    expect(canMergeBounds(undefined, {
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 0, col: 1 },
    })).toEqual({ ok: false, reason: "missing-sheet" });
  });

  it("looks up merge anchors and bounds for anchor and covered cells", () => {
    const sheet = worksheet({
      [cellKey(2, 3)]: { start: { row: 2, col: 3 }, end: { row: 4, col: 5 } },
    });

    expect(getMergeInfo(sheet, { row: 2, col: 3 })).toEqual({
      anchor: { row: 2, col: 3 },
      region: { start: { row: 2, col: 3 }, end: { row: 4, col: 5 } },
      isAnchor: true,
    });
    expect(getMergeInfo(sheet, { row: 3, col: 4 })?.isAnchor).toBe(false);
    expect(resolveMergeAnchor(sheet, { row: 3, col: 4 })).toEqual({ row: 2, col: 3 });
    expect(getMergeBounds(sheet, { row: 3, col: 4 })).toEqual({
      topLeft: { row: 2, col: 3 },
      bottomRight: { row: 4, col: 5 },
    });
    expect(getMergeBounds(sheet, { row: 0, col: 0 })).toEqual({
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 0, col: 0 },
    });
  });

  it("finds intersections and expands ranges to cover touched merges", () => {
    const sheet = worksheet({
      [cellKey(0, 1)]: { start: { row: 0, col: 1 }, end: { row: 1, col: 2 } },
      [cellKey(1, 3)]: { start: { row: 1, col: 3 }, end: { row: 2, col: 4 } },
    });

    expect(findIntersectingMerges(sheet, {
      topLeft: { row: 1, col: 2 },
      bottomRight: { row: 1, col: 3 },
    }).map(({ key }) => key)).toEqual([cellKey(0, 1), cellKey(1, 3)]);

    expect(expandBoundsToMergedRegions(sheet, {
      topLeft: { row: 1, col: 2 },
      bottomRight: { row: 1, col: 3 },
    })).toEqual({
      topLeft: { row: 0, col: 1 },
      bottomRight: { row: 2, col: 4 },
    });
  });

  it("initializes missing merge maps for workbook callers", () => {
    const sheet = worksheet() as Omit<Worksheet, "merges"> & { merges?: Worksheet["merges"] };
    delete sheet.merges;

    const merges = ensureSheetMerges(sheet as Worksheet);
    expect(merges).toEqual({});
    expect(sheet.merges).toBe(merges);
  });
});
