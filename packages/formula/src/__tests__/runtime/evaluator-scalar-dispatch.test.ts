import {captureEvaluationClock} from "@msheet/core/temporal";
import {resolveValueConversion} from "../../coercion";
import {expect, it} from "vitest";
import {numberBackend, createOwnedNumericBackend} from "@msheet/core/numeric";
import {ErrorType, SpreadsheetError} from "@msheet/core/errors";
import type {CellValue} from "@msheet/core/types";
import {evaluate} from "../../evaluator";
import {parse} from "../../parser";
import {tokenize} from "../../tokenizer";

it("keeps scalar operand order, numeric services, error short circuits and expression accounting", () => {
  const calls: number[] = []; let steps = 0, arrays = 0;
  let left: CellValue = numberBackend.fromNumber(2), right: CellValue = numberBackend.fromNumber(3);
  const numeric = createOwnedNumericBackend({...numberBackend, add: (a, b) => numberBackend.fromNumber(a.value + b.value + 10)});
  const ctx = {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numeric), currentSheet: "Sheet1", numeric,
    getCellValue: (_sheet: string, _row: number, col: number) => {calls.push(col); return col === 0 ? left : right;},
    getRangeValues: () => [], resources: {step: () => {steps++;}, reserveArray: () => {arrays++;}},
  };
  expect(evaluate(parse(tokenize("A1+B1")), ctx)).toEqual({kind: "number", value: 15});
  expect(calls).toEqual([0, 1]); expect(steps).toBe(3); expect(arrays).toBe(0);
  calls.length = 0; steps = 0;
  left = new SpreadsheetError(ErrorType.DIV0);
  expect(evaluate(parse(tokenize("A1=B1")), ctx)).toBe(left);
  expect(calls).toEqual([0]); expect(steps).toBe(2); expect(arrays).toBe(0);
  calls.length = 0; steps = 0;
  left = "Mixed"; right = "mIXED";
  expect(evaluate(parse(tokenize("A1=B1")), ctx)).toBe(true);
  expect(calls).toEqual([0, 1]); expect(steps).toBe(3); expect(arrays).toBe(0);
});

it("broadcasts reference operands and charges array cells while preserving embedded errors", () => {
  const error = new SpreadsheetError(ErrorType.NA);
  let steps = 0; const arrays: number[][] = [];
  const ctx = {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numberBackend), currentSheet: "Sheet1", numeric: numberBackend, getCellValue: () => null,
    getRangeValues: () => [[numberBackend.fromNumber(1)], [error], [numberBackend.fromNumber(3)]],
    resources: {step: () => {steps++;}, reserveArray: (height: number, width: number) => {arrays.push([height, width]);}},
  };
  const result = evaluate(parse(tokenize("A1:A3+2")), ctx);
  expect(result).toEqual({kind: "array", height: 3, width: 1, values: [[{kind: "number", value: 3}], [error], [{kind: "number", value: 5}]]});
  expect(arrays).toEqual([[3, 1]]); expect(steps).toBe(3);
});
