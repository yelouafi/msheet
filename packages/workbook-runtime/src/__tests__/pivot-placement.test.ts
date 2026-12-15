import { expect, it } from "vitest";
import { preparePivotPlacement } from "../features/pivot-placement";
import { CellEditor } from "../internal/cell-store";
import type { AuthoredCell, CalculatedCell } from "../model/workbook";

function fixture(): Parameters<typeof preparePivotPlacement>[0] {
  return {pivotId: "pivot", sheetId: "report", anchor: {row: 2, col: 2}, layout: {width: 3, height: 4},
    sheet: {gridRows: 5, gridCols: 5, cells: null, merges: {}}, calculatedCells: null,
    source: {id: "source", sheetId: "data", range: {start: {row: 0, col: 0}, end: {row: 5, col: 1}}}, tables: [], pivots: []};
}
const overlap = {start: {row: 4, col: 4}, end: {row: 8, col: 8}};

it("returns a proposed region and grid growth without changing the candidate sheet", () => {
  const input = fixture();
  const result = preparePivotPlacement(input);
  expect(result).toMatchObject({status: "prepared", gridRows: 6, gridCols: 5, region: {range: {start: {row: 2, col: 2}, end: {row: 5, col: 4}}}});
  expect(input.sheet!.gridRows).toBe(5);
  expect(preparePivotPlacement({...input, layout: {width: 0, height: 0}})).toMatchObject({status: "prepared", region: null, gridRows: 5});
});

it("rejects invalid and overflowing placement before deriving a region", () => {
  const input = fixture();
  expect(preparePivotPlacement({...input, sheet: undefined})).toMatchObject({code: "missingDestinationSheet"});
  expect(preparePivotPlacement({...input, anchor: {row: 5, col: 0}})).toMatchObject({code: "destinationOutOfBounds"});
  for (const width of [-1, 0.5, NaN, Infinity, Number.MAX_SAFE_INTEGER]) {
    expect(preparePivotPlacement({...input, layout: {width, height: 2}})).toMatchObject({code: "invalidDestination"});
  }
});

it("checks source, merge, table and final sibling Pivot regions with sheet ownership", () => {
  const input = fixture(), owner = {id: "other", sheetId: "report", range: overlap};
  expect(preparePivotPlacement({...input, source: owner})).toMatchObject({blocking: {kind: "source"}});
  expect(preparePivotPlacement({...input, sheet: {...input.sheet!, merges: {merged: overlap}}})).toMatchObject({blocking: {kind: "merge", id: "merged"}});
  expect(preparePivotPlacement({...input, tables: [owner]})).toMatchObject({blocking: {kind: "table"}});
  expect(preparePivotPlacement({...input, pivots: [owner]})).toMatchObject({blocking: {kind: "pivot"}});
  expect(preparePivotPlacement({...input, pivots: [{...owner, id: "pivot"}]})).toMatchObject({status: "prepared"});
  expect(preparePivotPlacement({...input, pivots: [{...owner, sheetId: "elsewhere"}]})).toMatchObject({status: "prepared"});
});

it("preserves formatted blanks but rejects authored formulas and spill footprints", () => {
  const input = fixture();
  const cells = new CellEditor<AuthoredCell>(null);
  cells.set(3, 3, {content: {kind: "literal", input: "", value: null}, format: {displayFormat: "0.00"}});
  const formatted = cells.finish().cells;
  expect(preparePivotPlacement({...input, sheet: {...input.sheet!, cells: formatted}})).toMatchObject({status: "prepared"});
  const formula = new CellEditor<AuthoredCell>(formatted);
  formula.set(3, 3, {content: {kind: "formula", formula: '=IF(FALSE,1,"")'}});
  expect(preparePivotPlacement({...input, sheet: {...input.sheet!, cells: formula.finish().cells}})).toMatchObject({blocking: {kind: "cell"}});
  const calculated = new CellEditor<CalculatedCell>(null);
  calculated.set(0, 3, {value: null, spill: {kind: "anchor", width: 1, height: 4}});
  expect(preparePivotPlacement({...input, calculatedCells: calculated.finish().cells})).toMatchObject({blocking: {kind: "spill"}});
});

it("accepts last-cell output and rejects oversized metadata extents including an empty axis", () => {
  const input = {...fixture(), source: null, anchor: {row: 1048575, col: 16383},
    sheet: {gridRows: 1048576, gridCols: 16384, cells: null, merges: {}}, layout: {height: 1, width: 1}};
  expect(preparePivotPlacement(input)).toMatchObject({status: "prepared", gridRows: 1048576, gridCols: 16384});
  for (const layout of [{height: 2, width: 1}, {height: 1, width: 2}, {height: 0, width: 2}, {height: 2, width: 0}])
    expect(preparePivotPlacement({...input, layout})).toMatchObject({status: "rejected", code: "invalidDestination"});
});
