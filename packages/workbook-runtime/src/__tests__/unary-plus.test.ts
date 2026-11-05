import {captureEvaluationClock} from "@msheet/core/temporal";
import {resolveValueConversion} from "@msheet/formula/coercion";
import {describe, expect, it} from "vitest";
import {ErrorType, SpreadsheetError} from "@msheet/core/errors";
import {numberBackend} from "@msheet/core/numeric";
import type {CellValue} from "@msheet/core/types";
import type {EvalContext} from "@msheet/formula/eval-context";
import {evaluate} from "@msheet/formula/evaluator";
import {parse} from "@msheet/formula/parser";
import {tokenize} from "@msheet/formula/tokenizer";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {createFormulaEnvironment} from "../formula-environment";
import {FormulaProgramCompiler} from "../internal/formula-program-compiler";
import {canExecuteScalarPlan, scalarProgramTemplate} from "../internal/scalar-program-template";
import {createWorkbookRuntime} from "../index";

const registry = createFormulaEnvironment(FORMULA_FUNCTION_PACKS);
const n = (value: number) => numberBackend.fromNumber(value);
const cells: CellValue[][] = [["abc", "5", null, n(7), true, new SpreadsheetError(ErrorType.NA)], ["5"], [], ["x", null, "y"]];
function context(lazyTail: boolean): EvalContext {
  return {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numberBackend),
    currentSheet: "S", currentCell: {row: 2, col: 4}, numeric: numberBackend, functionRegistry: registry,
    getCellValue: (_sheet, row, col) => cells[col]?.[row] ?? null,
    getRangeValues: (_sheet, top, left, bottom, right) => Array.from({length: bottom - top + 1}, (_, r) =>
      Array.from({length: right - left + 1}, (_, c) => cells[left + c]?.[top + r] ?? null)),
    ...(lazyTail ? {
      getRangeExtent: (_sheet: string, top: number, _left: number, bottom: number) => Math.max(top - 1, Math.min(bottom, 5)),
      resources: {reserveArray: () => {}, reserveTail: () => {}},
    } : {}),
  };
}

// Excel 16.114.1, scripts/excel-probe.mjs, 2026-11-03. Function-bearing
// evaluator tests live here to use the real packs and the runtime scalar planner.
// The pre-existing MATCH blank-lookup bug is deferred to its own slice.
const astCases: readonly [string, unknown][] = [
  ["=ISREF(+A1)", false], ["=ISREF(+A1:A4)", false], ["=SUM(+A1:A4)", n(7)],
  ["=COUNT(+A2)", n(1)], ["=COUNT(+A4:A5)", n(1)], ["=ISTEXT(+A2)", true],
  ["=+A6", new SpreadsheetError(ErrorType.NA)], ["=ISNUMBER(+A3)", false], ["=SUM(+A2)", n(5)],
  ["=ROWS(+A1:A4)", n(4)], ["=+A2+0", n(5)],
  ["=ISLOGICAL(+A5)", true],
  ["=+A1:A4", {kind: "array", height: 4, width: 1, values: [["abc"], ["5"], [null], [n(7)]]}],
  ["=ISBLANK(+A3)", true], ["=LEN(+A3)", n(0)], ['=+A3=""', true], ["=ISTEXT(+A3)", false],
  ["=ISBLANK(INDEX(+A1:A4,3))", true], ["=TYPE(+A3)", n(1)],
  ['=+{1,"a",TRUE}', {kind: "array", height: 1, width: 3, values: [[n(1), "a", true]]}],
  ['=ISTEXT(INDEX(+{1,"a"},2))', true], ['=+"x"', "x"], ["=++A1", "abc"], ['=+A1&"!"', "abc!"],
  ["=-A1", new SpreadsheetError(ErrorType.VALUE)], ["=-B1", n(-5)], ["=B1%", n(0.05)],
  ["=--B1", n(5)], ["=ISTEXT(+-B1)", false],
  ["=AND(+A3)", false], ["=IF(+A3,1,2)", n(2)], ['=TEXT(+A3,"0")', "0"],
  ["=@+A1:A4", "abc"], ['=+A3&"|"', "|"],
  ['=CONCATENATE(+A3,"|")', "|"], ['=IF(+A3="","empty","no")', "empty"],
];

describe.each([false, true])("unary + Excel AST oracles (lazy-tail resources: %s)", lazyTail => {
  it.each(astCases)("evaluates %s", (formula, expected) => {
    expect(evaluate(parse(tokenize(formula.slice(1)), {functionRegistry: registry}), context(lazyTail))).toEqual(expected);
  });
});

it.each([
  ["=ISTEXT(+A2)", true], ["=ISBLANK(+A3)", true], ["=ISLOGICAL(+A5)", true],
  ["=ISNUMBER(+A3)", false], ["=ISTEXT(+A3)", false], ["=LEN(+A3)", n(0)],
  ["=+A2+0", n(5)], ['=+"x"', "x"], ["=++A1", "abc"], ['=+A1&"!"', "abc!"],
  ["=IF(+A3,1,2)", n(2)], ['=+A3&"|"', "|"], ['=IF(+A3="","empty","no")', "empty"],
  ["=ISTEXT(+-B1)", false], ["=-B1", n(-5)], ["=B1%", n(0.05)], ["=--B1", n(5)],
] as const)("executes %s with an eligible compiled scalar plan", (formula, expected) => {
  const compiler = new FormulaProgramCompiler(registry);
  try {
    const captured = compiler.compile(formula.slice(1));
    expect(captured.kind).toBe("compiled");
    const plan = scalarProgramTemplate(captured.capture.template);
    expect(plan).toBeDefined();
    if (!plan) throw Error("Expected a scalar program template");
    expect(canExecuteScalarPlan(plan, registry)).toBe(true);
    expect(plan.execute({...captured.capture, numberStart: 0, textStart: 0}, context(false))).toEqual(expected);
  } finally {compiler.close();}
});

it("recalculates unary + text identity and publishes updated spill values after edits", async () => {
  const runtime = createWorkbookRuntime({rows: 8, cols: 6, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
  const write = (writes: {row: number; col: number; input: string}[]) => runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes});
  const cell = (row: number, col: number) => runtime.snapshot().cell("sheet-1", {row, col});
  const spillValues = () => [0, 1, 2, 3].map(row => cell(row, 4)?.value);
  try {
    expect((await write([
      {row: 0, col: 0, input: "abc"}, {row: 1, col: 0, input: "'5"}, {row: 3, col: 0, input: "7"},
      {row: 0, col: 2, input: "=ISTEXT(+A2)"}, {row: 0, col: 4, input: "=+A1:A4"},
      {row: 5, col: 2, input: '=+{1,"a",TRUE}'},
    ])).status).toBe("committed");
    expect(cell(0, 2)?.value).toBe(true);
    expect(cell(0, 4)?.spill).toEqual({kind: "anchor", height: 4, width: 1});
    expect(spillValues()).toEqual(["abc", "5", {kind: "number", value: 0}, {kind: "number", value: 7}]);
    expect(cell(5, 2)?.spill).toEqual({kind: "anchor", height: 1, width: 3});
    expect([2, 3, 4].map(col => cell(5, col)?.value)).toEqual([{kind: "number", value: 1}, "a", true]);

    expect((await write([{row: 1, col: 0, input: "5"}])).status).toBe("committed");
    expect(cell(0, 2)?.value).toBe(false);
    expect(spillValues()).toEqual(["abc", {kind: "number", value: 5}, {kind: "number", value: 0}, {kind: "number", value: 7}]);

    expect((await write([{row: 1, col: 0, input: "'5"}, {row: 0, col: 0, input: "changed"}])).status).toBe("committed");
    expect(cell(0, 2)?.value).toBe(true);
    expect(cell(0, 4)?.spill).toEqual({kind: "anchor", height: 4, width: 1});
    expect(spillValues()).toEqual(["changed", "5", {kind: "number", value: 0}, {kind: "number", value: 7}]);
  } finally {runtime.dispose();}
});
