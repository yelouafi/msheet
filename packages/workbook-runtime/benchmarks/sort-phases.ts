import assert from "node:assert/strict";
import {CellEditor, readStoredCell} from "../src/internal/cell-store";
import {prepareRowSortPlan} from "../src/features/row-sort-plan";
import {prepareRowCellPermutation} from "../src/features/row-cell-permutation";
import {createCalculationBudget, resolveCalculationLimits} from "../src/model/calculation-limits";
import type {AuthoredCell, CalculatedCell} from "../src/model/workbook";
const count = Number(process.argv[2] ?? 50000);
assert(Number.isSafeInteger(count) && count > 1 && count <= 100000);
const editor = new CellEditor<AuthoredCell>(null), results = new CellEditor<CalculatedCell>(null);
for (let row = 0; row < count; row++) for (let col = 1; col <= 2; col++) {
  editor.set(row, col, {content: {kind: "formula", formula: col === 1 ? `=${row}+2` : "=0+2"}});
  results.set(row, col, {value: {kind: "number", value: col === 1 ? row + 2 : 2}});
}
const cells = editor.finish().cells, calculated = results.finish().cells;
const budget = createCalculationBudget(resolveCalculationLimits()), start = performance.now();
const order = prepareRowSortPlan({range: {start: {row: 0, col: 1}, end: {row: count - 1, col: 2}},
  grid: {rows: count, cols: 3}, keys: [{kind: "value", col: 1, order: "desc"}], locale: "en-US", cells, calculated}, budget);
const ordered = performance.now();
const permuted = prepareRowCellPermutation(cells, order.bounds, order.sourceRows, budget);
const finished = performance.now();
assert.equal(permuted.changes.length, count - count % 2);
for (let row = 0; row < count; row++) for (let col = 1; col <= 2; col++)
  assert.deepEqual(readStoredCell(permuted.cells, row, col), readStoredCell(cells, count - row - 1, col));
console.log(JSON.stringify({count, orderMs: ordered - start, cellsMs: finished - ordered,
  note: "Synchronous sort phases; every permuted record checked outside timing; no scheduler or recalculation."}));
