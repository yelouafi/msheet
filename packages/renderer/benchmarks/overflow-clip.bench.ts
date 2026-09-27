import {afterAll, bench, expect} from "vitest";
import type {SelectionState, Worksheet} from "@msheet/core/types";
import {cellKey} from "@msheet/core/cell-address";
import {cellBounds} from "@msheet/core/bounds";
import {buildGridLayoutMetrics, getBoundsLayoutRect} from "@msheet/grid-layout";
import {createCellDisplayResolver, getCellDisplayTextAlign} from "@msheet/session";
import {getGridOverflowTextClipRectForReader} from "../src/index";

const failures: unknown[] = [];
function checkedBench(name: string, run: () => void) {
  bench(name, () => {try {run();} catch (error) {failures.push(error); throw error;}});
}
const BENCH_LOCALE = "en-US";
const BENCH_DATE_ORDER = "browser" as const;
const BENCH_DECIMAL_SEPARATOR = ".";
const BENCH_THOUSANDS_SEPARATOR = ",";

const overflowLayout = buildGridLayoutMetrics({
  rows: 1,
  cols: 64,
  defaultColumnWidth: 80,
  defaultRowHeight: 24,
});
const overflowBounds = cellBounds({ row: 0, col: 10 });
const overflowRect = getBoundsLayoutRect(overflowLayout, overflowBounds);
if (!overflowRect) {
  throw new Error("Failed to build overflow clip benchmark layout.");
}
const overflowSelection: SelectionState = {
  activeCell: { row: 0, col: 10 },
  ranges: [{ start: { row: 0, col: 10 }, end: { row: 0, col: 10 } }],
};
const overflowSheet: Worksheet = {
  id: "sheet-1",
  name: "Sheet 1",
  cells: {
    [cellKey(0, 10)]: {
      input: "hello world",
      value: "hello world",
      format: { align: "left", wrapStyle: "overflow" },
    },
    [cellKey(0, 51)]: {
      input: "blocked",
      value: "blocked",
    },
  },
  borderEdges: {},
  merges: {},
  columnWidths: {},
  rowHeights: {},
};
const resolveOverflowDisplay = createCellDisplayResolver(
  BENCH_LOCALE,
  BENCH_DATE_ORDER,
  BENCH_DECIMAL_SEPARATOR,
  BENCH_THOUSANDS_SEPARATOR,
);
const resolveOverflowCellReadModel = (row: number, col: number) => {
  const coord = { row, col };
  return {
    coord,
    anchor: coord,
    bounds: cellBounds(coord),
    cell: overflowSheet.cells[cellKey(row, col)],
    isAnchor: true,
    isCovered: false,
    isMerged: false,
    isActive: overflowSelection.activeCell.row === row && overflowSelection.activeCell.col === col,
    isSelected:
      row === overflowSelection.ranges[0].start.row &&
      col === overflowSelection.ranges[0].start.col,
    isEditing: false,
  };
};


function clip() {
  return getGridOverflowTextClipRectForReader({
    layout: overflowLayout, bounds: overflowBounds, rect: overflowRect!,
    wrapStyle: "overflow", textAlign: getCellDisplayTextAlign(overflowSheet.cells[cellKey(0,10)]),
    resolveCellReadModel: resolveOverflowCellReadModel,
    resolveCellBackgroundColor: model => model.cell?.format?.bgColor ?? (model.isActive ? "#fff" : model.isSelected ? "#e8f0fe" : null),
    resolveCellDataBar: model => model.cell?.format?.dataBar,
    resolveCellDisplayText: model => resolveOverflowDisplay(model.cell).text,
    resolveCellIsBlank: model => !model.cell || (model.cell.input === "" && !model.cell.format?.displayFormat
      && (model.cell.value === null || model.cell.value === undefined || model.cell.value === "")),
    resolveCellIsMerged: model => model.isMerged,
  });
}
const expected = {left: 800, width: 3280};
expect(clip()).toEqual(expected);
let sink = 0;
checkedBench("overflow clip neighbor scan", () => {sink += clip().width;});
afterAll(() => {
  if (failures.length) throw failures[0];
  expect(clip()).toEqual(expected);
  expect(sink).toBeGreaterThan(0);
});
