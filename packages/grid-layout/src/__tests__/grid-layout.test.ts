import {expect, it} from "vitest";
import {buildGridLayoutMetrics} from "../grid-layout";

it("combines overlapping hidden intervals, sparse overrides and dimensions without expanding ranges", () => {
  const ranges = [{start: 5, end: 8}, {start: 1, end: 3}, {start: 2, end: 6}];
  const layout = buildGridLayoutMetrics({rows: 12, cols: 4, defaultRowHeight: 20, defaultColumnWidth: 80,
    hiddenRowRanges: ranges, hiddenRows: {10: true}, rowHeights: {0: 30, 11: 40}, hiddenColumnRanges: [{start: 1, end: 2}]});
  expect(layout.rowBoundaries).toEqual([0, 30, 30, 30, 30, 30, 30, 30, 30, 30, 50, 50, 90]);
  expect(layout.columnBoundaries).toEqual([0, 80, 80, 80, 160]);
  expect(ranges[0]).toEqual({start: 5, end: 8});
});
