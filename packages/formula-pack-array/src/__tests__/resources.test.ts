import {captureEvaluationClock} from "@msheet/core/temporal";
import {resolveValueConversion} from "@msheet/formula/coercion";
import { expect, it, vi } from "vitest";
import { numberBackend } from "@msheet/core/numeric";
import { SpreadsheetError } from "@msheet/core/errors";
import { evaluate } from "@msheet/formula/evaluator";
import { parse } from "@msheet/formula/parser";
import { tokenize } from "@msheet/formula/test-utils/conformity";
import { createFormulaFunctionRegistry } from "@msheet/formula/function-registry";
import { FORMULA_FUNCTION_PACK } from "../index";
import { FORMULA_FUNCTION_PACK as LOGICAL_PACK } from "@msheet/formula-pack-logical";
import { isArrayLikeValue } from "@msheet/formula/reference-value";

it.each(["SEQUENCE(3,4)", "RANDARRAY(3,4)"])("reserves %s before generating values", formula => {
  const registry = createFormulaFunctionRegistry([FORMULA_FUNCTION_PACK, LOGICAL_PACK]);
  const add = vi.fn(numberBackend.add), random = vi.spyOn(Math, "random");
  const reserveArray = vi.fn(() => {throw new Error("Allocation rejected");});
  try {
    const result = evaluate(parse(tokenize(formula), {functionRegistry: registry}), {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, {...numberBackend, add}),
      currentSheet: "S", numeric: {...numberBackend, add}, functionRegistry: registry,
      getCellValue: () => null, getRangeValues: () => [], resources: {reserveArray},
    });
    expect(result).toBeInstanceOf(SpreadsheetError);
    expect(reserveArray).toHaveBeenCalledExactlyOnceWith(3, 4);
    expect(add).not.toHaveBeenCalled(); expect(random).not.toHaveBeenCalled();
  } finally {random.mockRestore();}
});

it.each(["TOROW", "TOCOL"])("uses the numeric backend for blank-to-zero conversion in %s", fn => {
  const registry = createFormulaFunctionRegistry([FORMULA_FUNCTION_PACK]);
  const fromNumber = vi.fn(numberBackend.fromNumber);
  const result = evaluate(parse(tokenize(`${fn}(A1:B1)`), {functionRegistry: registry}), {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, {...numberBackend, fromNumber}),
    currentSheet: "S", numeric: {...numberBackend, fromNumber}, functionRegistry: registry,
    getCellValue: () => null, getRangeValues: () => [[null, ""]],
  });
  expect(isArrayLikeValue(result)).toBe(true);
  if (!isArrayLikeValue(result)) throw new Error("Expected array");
  expect(result.values.flat()).toEqual([numberBackend.fromNumber(0), numberBackend.fromNumber(0)]);
  expect(fromNumber.mock.calls).toEqual([[0], [0]]);
});

it.each([
  ["MAP(B1:C2,LAMBDA(x,1+1))", 2, 2],
  ["SCAN(0,B1:C2,LAMBDA(a,x,1+1))", 2, 2],
  ["BYROW(B1:C2,LAMBDA(x,1+1))", 2, 1],
  ["BYCOL(B1:C2,LAMBDA(x,1+1))", 1, 2],
] as const)("reserves %s before invoking its lambda", (formula, height, width) => {
  const registry = createFormulaFunctionRegistry([FORMULA_FUNCTION_PACK, LOGICAL_PACK]);
  const reserveArray = vi.fn(() => { throw new Error("Allocation rejected"); });
  const add = vi.fn(numberBackend.add);
  const result = evaluate(parse(tokenize(formula), {functionRegistry: registry}), {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, {...numberBackend, add}),
    currentSheet: "S", numeric: {...numberBackend, add}, functionRegistry: registry,
    getCellValue: () => null, getRangeValues: () => [[null, null], [null, null]], resources: {reserveArray},
  });
  expect(result).toBeInstanceOf(SpreadsheetError);
  expect(reserveArray).toHaveBeenCalledExactlyOnceWith(height, width);
  expect(add).not.toHaveBeenCalled();
});

it.each([
  ["BYROW(B1:C2,LAMBDA(x,1+1))", [2, 1], [1, 2]],
  ["BYCOL(B1:C2,LAMBDA(x,1+1))", [1, 2], [2, 1]],
] as const)("reserves temporary slices in %s", (formula, output, slice) => {
  const registry = createFormulaFunctionRegistry([FORMULA_FUNCTION_PACK, LOGICAL_PACK]);
  const reserveArray = vi.fn().mockImplementationOnce(() => {}).mockImplementation(() => { throw new Error("Slice rejected"); });
  const add = vi.fn(numberBackend.add);
  const result = evaluate(parse(tokenize(formula), {functionRegistry: registry}), {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, {...numberBackend, add}),
    currentSheet: "S", numeric: {...numberBackend, add}, functionRegistry: registry,
    getCellValue: () => null, getRangeValues: () => [[null, null], [null, null]], resources: {reserveArray},
  });
  expect(result).toBeInstanceOf(SpreadsheetError);
  expect(reserveArray.mock.calls).toEqual([output, slice]);
  expect(add).not.toHaveBeenCalled();
});

it("does not reserve an output matrix for scalar REDUCE", () => {
  const registry = createFormulaFunctionRegistry([FORMULA_FUNCTION_PACK, LOGICAL_PACK]);
  const reserveArray = vi.fn(() => { throw new Error("Unexpected allocation"); });
  const result = evaluate(parse(tokenize("REDUCE(0,B1:C2,LAMBDA(a,x,a+1))"), {functionRegistry: registry}), {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numberBackend),
    currentSheet: "S", numeric: numberBackend, functionRegistry: registry,
    getCellValue: () => null, getRangeValues: () => [[null, null], [null, null]], resources: {reserveArray},
  });
  expect(result).toEqual(numberBackend.fromNumber(4));
  expect(reserveArray).not.toHaveBeenCalled();
});

it.each([
  ["EXPAND(B1:B1,3,4,0)", 3, 4],
  ["MAKEARRAY(3,4,LAMBDA(r,c,r+c))", 3, 4],
  ["MUNIT(3)", 3, 3],
  ["HSTACK(1,2,3,4)", 1, 4],
  ["VSTACK(1,2,3,4)", 4, 1],
] as const)("reserves the output of %s before generating values", (formula, height, width) => {
  const registry = createFormulaFunctionRegistry([FORMULA_FUNCTION_PACK, LOGICAL_PACK]);
  const reserveArray = vi.fn(() => { throw new Error("Allocation rejected"); });
  const fromNumber = vi.fn(numberBackend.fromNumber);
  const result = evaluate(parse(tokenize(formula), {functionRegistry: registry}), {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, {...numberBackend, fromNumber}),
    currentSheet: "S", numeric: {...numberBackend, fromNumber}, functionRegistry: registry,
    getCellValue: () => null, getRangeValues: () => [[null]], resources: {reserveArray},
  });
  expect(result).toBeInstanceOf(SpreadsheetError);
  expect(reserveArray).toHaveBeenCalledExactlyOnceWith(height, width);
  // MAKEARRAY's lambda arguments and MUNIT's cells must not be generated.
  expect(fromNumber).not.toHaveBeenCalled();
});


it.each([
  ["TAKE(B1:C2,1)", 1, 2],
  ["DROP(B1:C2,1)", 1, 2],
  ["CHOOSECOLS(B1:C2,1)", 2, 1],
  ["CHOOSEROWS(B1:C2,1)", 1, 2],
  ["FILTER(B1:C2,D1:D2)", 2, 2],
  ["SORT(B1:C2)", 2, 2],
  ["SORTBY(B1:C2,D1:D2)", 2, 2],
  ["UNIQUE(B1:C2)", 1, 2],
  ["TRIMRANGE(B1:C2)", 2, 2],
] as const)("reserves projected output for %s", (formula, height, width) => {
  const registry = createFormulaFunctionRegistry([FORMULA_FUNCTION_PACK]);
  const reserveArray = vi.fn(() => { throw new Error("Allocation rejected"); });
  const result = evaluate(parse(tokenize(formula), {functionRegistry: registry}), {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numberBackend),
    currentSheet: "S", numeric: numberBackend, functionRegistry: registry,
    getCellValue: () => null,
    getRangeValues: (_sheet, startRow, startCol, endRow, endCol) =>
      Array.from({length: endRow - startRow + 1}, () =>
        Array.from({length: endCol - startCol + 1}, () => numberBackend.fromNumber(1))),
    resources: {reserveArray},
  });
  expect(result).toBeInstanceOf(SpreadsheetError);
  expect(reserveArray).toHaveBeenCalledExactlyOnceWith(height, width);
});


it.each([
  ["TRANSPOSE(B1:D2)", [[3, 2]]],
  ["TOROW(B1:D2)", [[1, 6]]],
  ["TOCOL(B1:D2)", [[1, 6], [6, 1]]],
  ["WRAPROWS(B1:D1,2)", [[1, 3], [2, 2]]],
  ["WRAPCOLS(B1:B3,2)", [[3, 1], [2, 2]]],
] as const)("accounts for output and intermediate matrices of %s", (formula, reservations) => {
  const registry = createFormulaFunctionRegistry([FORMULA_FUNCTION_PACK]);
  const reserveArray = vi.fn();
  evaluate(parse(tokenize(formula), {functionRegistry: registry}), {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numberBackend),
    currentSheet: "S", numeric: numberBackend, functionRegistry: registry,
    getCellValue: () => null,
    getRangeValues: (_sheet, startRow, startCol, endRow, endCol) =>
      Array.from({length: endRow - startRow + 1}, () =>
        Array.from({length: endCol - startCol + 1}, () => numberBackend.fromNumber(1))),
    resources: {reserveArray},
  });
  expect(reserveArray.mock.calls).toEqual(reservations);
});

it.each(["TOROW(B1:D1,1)", "TOCOL(B1:D1,1)"])("reserves only retained cells when %s ignores blanks", formula => {
  const registry = createFormulaFunctionRegistry([FORMULA_FUNCTION_PACK]);
  const reserveArray = vi.fn((height: number, width: number) => {
    if (height * width > 1) throw new Error("Too large");
  });
  const result = evaluate(parse(tokenize(formula), {functionRegistry: registry}), {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numberBackend),
    currentSheet: "S", numeric: numberBackend, functionRegistry: registry,
    getCellValue: () => null, getRangeValues: () => [[null, numberBackend.fromNumber(1), null]],
    resources: {reserveArray},
  });
  expect(result).not.toBeInstanceOf(SpreadsheetError);
  expect(reserveArray).toHaveBeenCalledWith(1, 1);
});
