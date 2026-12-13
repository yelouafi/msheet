import {expect, it} from "vitest";
import {numberBackend} from "@msheet/core/numeric";
import {captureEvaluationClock} from "@msheet/core/temporal";
import {resolveValueConversion} from "@msheet/formula/coercion";
import type {EvalContext} from "@msheet/formula/eval-context";
import {evaluate} from "@msheet/formula/evaluator";
import {createFormulaFunctionRegistry} from "@msheet/formula/function-registry";
import {parse} from "@msheet/formula/parser";
import {tokenize} from "@msheet/formula/tokenizer";
import {FORMULA_FUNCTION_PACK} from "../index";
import {runAuditCase} from "./harness";

it.each([
  "SUBTOTAL(9,(Filtered!A1:A2,Plain!A1:A2))",
  "SUBTOTAL(9,(Plain!A1:A2,Filtered!A1:A2))",
])("mixed-sheet union uses each area's mode: %s", formula => {
  const registry = createFormulaFunctionRegistry([FORMULA_FUNCTION_PACK]);
  const context: EvalContext = {
    currentSheet: "Filtered", numeric: numberBackend, functionRegistry: registry,
    clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")),
    conversion: resolveValueConversion({locale: "en-US"}, numberBackend),
    isSheetFilterMode: sheet => sheet === "Filtered",
    isRowManuallyHidden: (_sheet, row) => row === 1,
    getCellValue: (sheet, row) => numberBackend.fromNumber((sheet === "Filtered" ? [1, 2] : [4, 6])[row]),
    getRangeValues(sheet, top, left, bottom, right) {
      return Array.from({length: bottom - top + 1}, (_, row) =>
        Array.from({length: right - left + 1}, (_, col) => context.getCellValue(sheet, top + row, left + col)));
    },
  };
  expect(evaluate(parse(tokenize(formula), {functionRegistry: registry}), context)).toEqual({kind: "number", value: 11});
});

it.each([
  {mode: false, kind: "manual", hiddenRows: [2], filteredRows: [], nine: 31, oneOhNine: 27},
  {mode: true, kind: "manual", hiddenRows: [2], filteredRows: [], nine: 27, oneOhNine: 27},
  {mode: false, kind: "filter", hiddenRows: [], filteredRows: [2], nine: 27, oneOhNine: 27},
  {mode: true, kind: "filter", hiddenRows: [], filteredRows: [2], nine: 27, oneOhNine: 27},
  // The host exposes collapsed groups through the same hidden-row query.
  {mode: false, kind: "group", hiddenRows: [2], filteredRows: [], nine: 31, oneOhNine: 27},
  {mode: true, kind: "group", hiddenRows: [2], filteredRows: [], nine: 27, oneOhNine: 27},
])("SUBTOTAL 9/109 mode=$mode ignores $kind rows according to the host", spec => {
  const context = {filterMode: spec.mode, hiddenRows: spec.hiddenRows, filteredRows: spec.filteredRows};
  runAuditCase({formula: "=SUBTOTAL(9,A1:A5)", grid: [[1], [2], [4], [8], [16]], context, expected: spec.nine});
  runAuditCase({formula: "=SUBTOTAL(109,A1:A5)", grid: [[1], [2], [4], [8], [16]], context, expected: spec.oneOhNine});
});
it.each([false, true])("nested SUBTOTAL still skips in mode=%s; AGGREGATE options stay unchanged", filterMode => {
  const context = {filterMode, hiddenRows: [2], cellInputs: {"4,0": "=SUBTOTAL(9,A1:A4)"}};
  runAuditCase({formula: "=SUBTOTAL(9,A1:A5)", grid: [[1], [2], [4], [8], [15]], context, expected: filterMode ? 11 : 15});
  runAuditCase({formula: "=SUBTOTAL(109,A1:A5)", grid: [[1], [2], [4], [8], [15]], context, expected: 11});
  runAuditCase({formula: "=AGGREGATE(9,4,A1:A5)", grid: [[1], [2], [4], [8], [15]], context, expected: 30});
});
