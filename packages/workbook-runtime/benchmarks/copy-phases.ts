import assert from "node:assert/strict";
import {CellEditor, readStoredCell} from "../src/internal/cell-store";
import {prepareCopyRangeSource} from "../src/features/copy-range-source";
import {prepareCopyRangeComments} from "../src/features/copy-range-comments";
import {copyRangeCells} from "../src/features/copy-range-cells";
import {createCalculationBudget, resolveCalculationLimits} from "../src/model/calculation-limits";
import type {AuthoredCell, CalculatedCell} from "../src/model/workbook";

const count = Number(process.argv[2] ?? 50000);
assert(Number.isSafeInteger(count) && count > 0 && count <= 100000);
const editor = new CellEditor<AuthoredCell>(null), calculated = new CellEditor<CalculatedCell>(null);
for (let row = 0; row < count; row++) {
  editor.set(row, 0, {content: {kind: "formula", formula: `=${row}+2`}});
  calculated.set(row, 0, {value: {kind: "number", value: row + 2}});
}
const cells = editor.finish().cells, values = calculated.finish().cells;
const bounds = {topLeft: {row: 0, col: 0}, bottomRight: {row: count - 1, col: 0}};
const budget = createCalculationBudget(resolveCalculationLimits()), times: Record<string, number> = {};
function measure<T>(name: string, operation: () => T): T {
  const start = performance.now(), result = operation();
  times[name] = performance.now() - start;
  return result;
}
const captured = measure("sourceMs", () => prepareCopyRangeSource({cells, calculated: values, rows: count, cols: 3}, bounds, budget));
const comments = measure("commentsMs", () => prepareCopyRangeComments(captured, bounds, [], budget));
const copied = measure("cellsMs", () => copyRangeCells({cells: comments, name: "Sheet1", rows: count, cols: 3},
  {cells, rows: count, cols: 3}, bounds, {row: 0, col: 1}, budget));
assert.equal(copied.changes.length, count);
for (let row = 0; row < count; row++) assert.deepEqual(readStoredCell(copied.cells, row, 1), readStoredCell(cells, row, 0));
console.log(JSON.stringify({count, ...times, note: "Synchronous phase timings; exact copied records checked outside timings; no scheduler or recalculation."}));
