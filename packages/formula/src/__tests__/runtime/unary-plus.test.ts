import {captureEvaluationClock} from "@msheet/core/temporal";
import {resolveValueConversion} from "../../coercion";
import {expect, it} from "vitest";
import {numberBackend, type NumericBackend} from "@msheet/core/numeric";
import {ErrorType, SpreadsheetError} from "@msheet/core/errors";
import type {CellValue} from "@msheet/core/types";
import type {EvalContext} from "../../eval-context";
import {compileScalarInstructions, evaluate, evaluateScalarInstructions, type ScalarInstruction} from "../../evaluator";
import {parse} from "../../parser";
import {tokenize} from "../../tokenizer";

const cells: CellValue[] = ["abc", "5", null, numberBackend.fromNumber(7), true, new SpreadsheetError(ErrorType.NA)];
const context: EvalContext = {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numberBackend),
  currentSheet: "S", numeric: numberBackend,
  getCellValue: (_sheet, row) => cells[row] ?? null,
  getRangeValues: (_sheet, top, _left, bottom) => cells.slice(top, bottom + 1).map(value => [value]),
};

const scalarCases: readonly [string, number, CellValue][] = [
  ["A1", 0, "abc"], ["A2", 1, "5"], ["A3", 2, null],
  ["A4", 3, {kind: "number", value: 7}], ["A5", 4, true], ["A6", 5, new SpreadsheetError(ErrorType.NA)],
];
it.each(scalarCases)("unary + preserves the scalar value of %s in the AST and both scalar executors", (address, row, expected) => {
  const instruction: ScalarInstruction = {type: "unaryOp", op: "+", operand: {type: "cellRef", row: 0, col: 1, sheet: undefined}};
  const parameters = {numbers: [row, 0], texts: [], numberStart: 0, textStart: 0};
  expect(evaluate(parse(tokenize(`+${address}`)), context)).toEqual(expected);
  expect(compileScalarInstructions(instruction)(parameters, context)).toEqual(expected);
  expect(evaluateScalarInstructions(instruction, parameters, context)).toEqual(expected);
});

it.each(["AST", "compiled scalar", "interpreted scalar"] as const)("unary + preserves numeric identity with a custom backend in the %s path", path => {
  const numeric: NumericBackend = {
    ...numberBackend,
    mul: (a, b) => ({kind: "number", value: a.value * b.value + 10}),
  };
  const ctx: EvalContext = {...context, numeric, conversion: resolveValueConversion({locale:"en-US"}, numeric)};
  const instruction: ScalarInstruction = {type: "unaryOp", op: "+", operand: {type: "cellRef", row: 0, col: 1, sheet: undefined}};
  const parameters = {numbers: [3, 0], texts: [], numberStart: 0, textStart: 0};
  const result = path === "AST" ? evaluate(parse(tokenize("+A4")), ctx)
    : path === "compiled scalar" ? compileScalarInstructions(instruction)(parameters, ctx)
    : evaluateScalarInstructions(instruction, parameters, ctx);
  expect(result).toEqual({kind: "number", value: 7});
});

it("unary + dereferences a range and preserves every array element including blanks and errors", () => {
  expect(evaluate(parse(tokenize("+A1:A6")), context)).toEqual({
    kind: "array", height: 6, width: 1,
    values: [["abc"], ["5"], [null], [{kind: "number", value: 7}], [true], [new SpreadsheetError(ErrorType.NA)]],
  });
  expect(evaluate(parse(tokenize('+{1,"a",TRUE}')), context)).toEqual({
    kind: "array", height: 1, width: 3, values: [[{kind: "number", value: 1}, "a", true]],
  });
});
