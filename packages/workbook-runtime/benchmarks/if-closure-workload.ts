import assert from "node:assert/strict";
import {ErrorType, SpreadsheetError, isError} from "@msheet/core/errors";
import {coerceToLogical} from "@msheet/formula/coercion";
import type {EvalContext} from "@msheet/formula/eval-context";
import {isArrayLikeValue, type FormulaResult} from "@msheet/formula/reference-value";
import {FORMULA_FUNCTION_PACK as logical} from "@msheet/formula-pack-logical";
import {WorkbookRuntime} from "../src/WorkbookRuntime";
import {readStoredCell} from "../src/internal/cell-store";

// Installed only in the diagnostic bundle. This is one shared executable shape
// for =IF(A1,Bn,Cn); the row is a parameter, and reads use the real context.
type Probe = (location: {row: number; col: number}, ctx: EvalContext) => FormulaResult;
declare global { var __ifClosureProbe: Probe | undefined; }
if (process.env.IF_PROBE_VARIANT === "closure") globalThis.__ifClosureProbe = ({row, col}, ctx) => {
  assert.equal(col, 3);
  const valueError = () => new SpreadsheetError(ErrorType.VALUE);
  try {ctx.resources?.step?.();} catch {return valueError();} // function call
  // The calculation context wraps this lookup to record the active IF
  // implementation in the formula's dependency metadata.
  const definition = ctx.functionRegistry?.getFunctionDefinition("if")
    ?? ctx.functionRegistry?.resolveFunctionDefinition("IF");
  assert(definition && definition.id === "if" && !definition.volatile);
  let condition: FormulaResult;
  try {ctx.resources?.step?.(); condition = ctx.getCellValue(ctx.currentSheet, 0, 0);} catch {return valueError();}
  if (isError(condition)) return condition;
  assert(!isArrayLikeValue(condition), "This diagnostic covers scalar IF conditions only.");
  const logical = coerceToLogical(condition);
  if (isError(logical)) return logical;
  const branchCol = logical ? 1 : 2;
  try {ctx.resources?.step?.(); return ctx.getCellValue(ctx.currentSheet, row, branchCol);} catch {return valueError();}
};

const count = Number(process.env.IF_PROBE_COUNT ?? 1000);
const warmups = Number(process.env.IF_PROBE_WARMUPS ?? 2);
const iterations = Number(process.env.IF_PROBE_ITERATIONS ?? 5);
const shape = process.env.IF_PROBE_SHAPE ?? "switch";
assert(shape === "stable" || shape === "switch");
assert(Number.isInteger(count) && count > 0 && Number.isInteger(warmups) && warmups >= 0
  && Number.isInteger(iterations) && iterations > 0);
const sheetId = "sheet-1";
const runtime = new WorkbookRuntime({rows: count + 1, cols: 4, formulaFunctionPacks: [logical]}, error => {throw error;});
try {
  const writes = [{row: 0, col: 0, input: "1"}];
  for (let row = 1; row <= count; row++) writes.push(
    {row, col: 1, input: String(row + 1)},
    {row, col: 2, input: String(row + 1)},
    {row, col: 3, input: `=IF(A1,B${row + 1},C${row + 1})`},
  );
  const setupStart = performance.now();
  assert.equal((await runtime.execute({kind: "cells.write", sheetId, writes})).status, "committed");
  const initialWriteMs = performance.now() - setupStart;
  const samples: number[] = [];
  const traces: number[] = [];
  for (let step = 0; step < warmups + iterations; step++) {
    const source = shape === "switch" ? step % 2 : step + 2;
    const before = runtime.read().state.calculation;
    const start = performance.now();
    assert.equal((await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: String(source)}]})).status, "committed");
    const ms = performance.now() - start;
    const state = runtime.read().state;
    let changedTraces = 0;
    for (let row = 1; row <= count; row++) {
      const cell = readStoredCell(state.calculation.cells[sheetId], row, 3);
      assert(cell.present && cell.value.value && typeof cell.value.value === "object"
        && cell.value.value.kind === "number");
      assert.equal(cell.value.value.value, row + 1);
      const trace = readStoredCell(state.calculation.dependencies[sheetId], row, 3);
      const oldTrace = readStoredCell(before.dependencies[sheetId], row, 3);
      assert(trace.present && oldTrace.present);
      if (trace.value !== oldTrace.value) changedTraces++;
      assert.deepEqual(JSON.parse(JSON.stringify(trace.value)), {
        visibility: [], tables: [], functions: [{id: "if", volatile: false}], occupancy: [],
        values: [
          {sheet: "SHEET1", top: 0, bottom: 0, left: 0, right: 0},
          {sheet: "SHEET1", top: row, bottom: row, left: source ? 1 : 2, right: source ? 1 : 2},
        ],
        inputs: [], names: [],
      });
      const stamp = readStoredCell(state.calculation.formulaEvaluations[sheetId], row, 3);
      assert(stamp.present && stamp.value === state.evaluation);
    }
    assert.equal(changedTraces, shape === "switch" ? count : 0);
    if (step >= warmups) {samples.push(ms); traces.push(changedTraces);}
  }
  const sorted = [...samples].sort((a, b) => a - b);
  console.log(JSON.stringify({variant: process.env.IF_PROBE_VARIANT, shape, count, warmups, iterations,
    runtime: process.version, initialWriteMs, medianEditMs: sorted[Math.floor(sorted.length / 2)],
    samples, traces, rssMiB: process.memoryUsage().rss / 1048576}));
} finally {
  runtime.dispose();
  globalThis.__ifClosureProbe = undefined;
}
