import assert from "node:assert/strict";
import {CellEditor, readStoredCell} from "../src/internal/cell-store";
import {fillRangeCells} from "../src/features/fill-range-cells";
import {createCalculationBudget, resolveCalculationLimits} from "../src/model/calculation-limits";
import type {AuthoredCell} from "../src/model/workbook";

const count = Number(process.argv[2] ?? 50000);
assert(Number.isSafeInteger(count) && count > 1 && count <= 100000);
const editor = new CellEditor<AuthoredCell>(null);
for (let row = 0; row < count; row++) editor.set(row, 0, {content: {kind: "formula", formula: `=${row}+2`}});
const cells = editor.finish().cells, started = performance.now();
const result = fillRangeCells({cells, name: "Sheet1", rows: count, cols: 3},
  {start: {row: 0, col: 0}, end: {row: count - 1, col: 0}}, "down", {kind: "copy"},
  createCalculationBudget(resolveCalculationLimits()));
const fillCellsMs = performance.now() - started;
assert.equal(result.changes.length, count - 1);
for (let row = 0; row < count; row++) assert.deepEqual(readStoredCell(result.cells, row, 0),
  {present: true, value: {content: {kind: "formula", formula: "=0+2"}}});
console.log(JSON.stringify({count, fillCellsMs,
  note: "Synchronous cell-fill phase only; every resulting record checked outside timing; no scheduler or recalculation."}));
