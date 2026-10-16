import {expect, it} from "vitest";
import {numberBackend} from "@msheet/core/numeric";
import {ErrorType, SpreadsheetError} from "@msheet/core/errors";
import type {CellValue} from "@msheet/core/types";
import type {EvalContext} from "../../eval-context";
import {evaluate, evaluateScalarInstructions, type ScalarInstruction} from "../../evaluator";
import {parse} from "../../parser";
import {tokenize} from "../../tokenizer";
import {createArrayValue} from "../../reference-value";

const parameters = {numbers: [0, 0, 0, 1], texts: ["01.00"], numberStart: 0, textStart: 0};
const left: ScalarInstruction = {type: "cellRef", sheet: undefined, row: 0, col: 1};
const right: ScalarInstruction = {type: "cellRef", sheet: undefined, row: 2, col: 3};

it("uses the current numeric backend and exact literal spelling with ordinary node accounting", () => {
  const calls: string[] = [];
  const ctx: EvalContext = {currentSheet: "S", getCellValue: () => numberBackend.fromNumber(2), getRangeValues: () => [],
    numeric: {...numberBackend, parseFormulaLiteral: text => {calls.push(text); return numberBackend.fromNumber(7);},
      add: (a, b) => numberBackend.fromNumber(a.value + b.value + 10)}, resources: {step: () => {calls.push("step");}}};
  const plan: ScalarInstruction = {type: "binaryOp", op: "+", left, right: {type: "number", literal: 0}};
  expect(evaluateScalarInstructions(plan, parameters, ctx)).toEqual({kind: "number", value: 19});
  expect(calls).toEqual(["step", "step", "step", "01.00"]);
});

it.each(["+", "-", "*", "/", "^", "&", "=", "<>", ">", "<", ">=", "<="])("preserves operator %s and read/step order", op => {
  const events: string[] = [];
  const ctx: EvalContext = {currentSheet: "S", numeric: numberBackend, getRangeValues: () => [],
    getCellValue: (sheet, row, col) => {events.push(`${sheet}:${row}:${col}`); return numberBackend.fromNumber(col ? 3 : 2);},
    resources: {step: () => {events.push("step");}}};
  const result = evaluateScalarInstructions({type: "binaryOp", op, left, right}, parameters, ctx);
  expect(events).toEqual(["step", "step", "S:0:0", "step", "S:0:1"]);
  events.length = 0;
  expect(result).toEqual(evaluate(parse(tokenize(`A1${op}B1`)), ctx));
  expect(events).toEqual(["step", "step", "S:0:0", "step", "S:0:1"]);
  if (op === "+") expect(result).toEqual({kind: "number", value: 5});
});

it("short circuits an error on the left and catches throwing node charges before a read", () => {
  const error = new SpreadsheetError(ErrorType.DIV0), events: string[] = [];
  const ctx: EvalContext = {currentSheet: "S", numeric: numberBackend, getRangeValues: () => [],
    getCellValue: (_s, _r, col) => {events.push(`read${col}`); return error;}, resources: {step: () => {events.push("step");}}};
  const plan: ScalarInstruction = {type: "binaryOp", op: "+", left, right};
  expect(evaluateScalarInstructions(plan, parameters, ctx)).toBe(error);
  expect(events).toEqual(["step", "step", "read0"]);
  events.length = 0;
  ctx.resources = {step: () => {events.push("step"); if (events.length === 2) throw Error("limit");}};
  expect(evaluateScalarInstructions(plan, parameters, ctx)).toMatchObject({type: ErrorType.VALUE});
  expect(events).toEqual(["step", "step"]);
});

it("retains lifting and allocation charges when scalar syntax reads array-like values", () => {
  const charges: number[][] = [], array = createArrayValue({height: 2, width: 1, values: [[numberBackend.fromNumber(1)], [numberBackend.fromNumber(2)]]});
  const ctx: EvalContext = {currentSheet: "S", numeric: numberBackend, getRangeValues: () => [],
    getCellValue: () => array as unknown as CellValue, resources: {reserveArray: (h, w) => {charges.push([h, w]);}}};
  const plan: ScalarInstruction = {type: "binaryOp", op: "+", left, right: {type: "number", literal: 0}};
  expect(evaluateScalarInstructions(plan, parameters, ctx)).toEqual({kind: "array", height: 2, width: 1,
    values: [[{kind: "number", value: 2}], [{kind: "number", value: 3}]]});
  expect(charges).toEqual([[2, 1]]);
  ctx.resources = {reserveArray: () => {throw Error("array limit");}};
  expect(evaluateScalarInstructions(plan, parameters, ctx)).toMatchObject({type: ErrorType.VALUE});
});

it("preserves unary/postfix coercion, string comparisons and thrown backend errors", () => {
  const ctx: EvalContext = {currentSheet: "S", numeric: numberBackend, getCellValue: () => "20", getRangeValues: () => []};
  expect(evaluateScalarInstructions({type: "postfixOp", operand: {type: "unaryOp", op: "-", operand: left}}, parameters, ctx)).toEqual({kind: "number", value: -0.2});
  ctx.numeric = {...numberBackend, mul: () => {throw Error("backend");}};
  expect(evaluateScalarInstructions({type: "unaryOp", op: "-", operand: left}, parameters, ctx)).toMatchObject({type: ErrorType.VALUE});
  ctx.getCellValue = (_s, _r, col) => col ? "MiX" : "mix";
  expect(evaluateScalarInstructions({type: "binaryOp", op: "=", left, right}, parameters, ctx)).toBe(true);
});

it("reads every literal and qualified coordinate from nonzero parameter offsets", () => {
  const reads: unknown[] = [], ctx: EvalContext = {currentSheet: "Current", numeric: numberBackend, getRangeValues: () => [],
    getCellValue: (sheet, row, col) => {reads.push([sheet, row, col]); return false;}};
  const shifted = {numbers: [999, 7, 8], texts: ["wrong", "01.00", "hello"], numberStart: 1, textStart: 1};
  expect(evaluateScalarInstructions({type: "number", literal: 0}, shifted, ctx)).toEqual({kind: "number", value: 1});
  expect(evaluateScalarInstructions({type: "string", value: 1}, shifted, ctx)).toBe("hello");
  expect(evaluateScalarInstructions({type: "boolean", value: true}, shifted, ctx)).toBe(true);
  expect(evaluateScalarInstructions({type: "boolean", value: false}, shifted, ctx)).toBe(false);
  expect(evaluateScalarInstructions({type: "error", errorType: ErrorType.REF}, shifted, ctx)).toMatchObject({type: ErrorType.REF});
  expect(evaluateScalarInstructions({type: "cellRef", row: 0, col: 1, sheet: "Other"}, shifted, ctx)).toBe(false);
  expect(reads).toEqual([["Other", 7, 8]]);
});

it.each([1, 2, 3, 4, 5])("stops before the charged node at resource step %s", failAt => {
  const reads: number[] = []; let steps = 0;
  const ctx: EvalContext = {currentSheet: "S", numeric: numberBackend, getRangeValues: () => [],
    getCellValue: (_sheet, _row, col) => {reads.push(col); return numberBackend.fromNumber(2);},
    resources: {step: () => {if (++steps === failAt) throw Error("limit");}}};
  const plan: ScalarInstruction = {type: "binaryOp", op: "+", left: {type: "unaryOp", op: "-", operand: left},
    right: {type: "postfixOp", operand: right}};
  expect(evaluateScalarInstructions(plan, parameters, ctx)).toMatchObject({type: ErrorType.VALUE});
  expect(steps).toBe(failAt);
  expect(reads).toEqual(failAt <= 3 ? [] : [0]);
});

it("validates fetched reference coordinates rather than scalar parameter indices", () => {
  const calls: number[][] = [];
  const ctx: EvalContext = {currentSheet: "S", numeric: numberBackend, getRangeValues: () => [],
    getCellValue: (_sheet, row, col) => {calls.push([row, col]); return numberBackend.fromNumber(9);}};
  const instruction: ScalarInstruction = {type: "cellRef", sheet: undefined, row: 0, col: 1};
  for (const numbers of [[1048576, 0], [0, 16384], [-1, 0], [0.5, 0]])
    expect(evaluateScalarInstructions(instruction, {...parameters, numbers}, ctx)).toMatchObject({type: ErrorType.REF});
  expect(calls).toEqual([]);
  expect(evaluateScalarInstructions(instruction, {...parameters, numbers: [1048575, 16383]}, ctx)).toEqual({kind: "number", value: 9});
  expect(calls).toEqual([[1048575, 16383]]);
});
