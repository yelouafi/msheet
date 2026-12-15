import {captureEvaluationClock} from "@msheet/core/temporal";
import {resolveValueConversion} from "../../coercion";
import { expect, it, vi } from "vitest";
import { numberBackend } from "@msheet/core/numeric";
import { SpreadsheetError } from "@msheet/core/errors";
import { evaluate } from "../../evaluator";
import { parse } from "../../parser";
import { tokenize } from "../../tokenizer";
import { createVectorizedFunctionImplementation } from "../../function-runner";

it("accounts for each evaluated expression node", () => {
  const step = vi.fn();
  expect(evaluate(parse(tokenize("1+2*3")), {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numberBackend), currentSheet: "S", numeric: numberBackend,
    getCellValue: () => null, getRangeValues: () => [], resources: {step}})).toEqual({kind: "number", value: 7});
  expect(step).toHaveBeenCalledTimes(5);
});

it.each(["B1:C1+1", "B1:C1>1"])("reserves lifted operator output for %s", formula => {
  const reserveArray = vi.fn(() => { throw new Error("Allocation rejected"); });
  const result = evaluate(parse(tokenize(formula)), {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numberBackend), currentSheet: "S", numeric: numberBackend,
    getCellValue: () => null, getRangeValues: () => [[null, null]], resources: {reserveArray}});
  expect(result).toBeInstanceOf(SpreadsheetError);
  expect(reserveArray).toHaveBeenCalledExactlyOnceWith(1, 2);
});

it.each([1, 2, 3, 4, 5, 6])("reserves vectorized output before invoking an implementation with %i arguments", arity => {
  const implementation = vi.fn(() => null);
  const run = createVectorizedFunctionImplementation({
    parameters: Array.from({length: arity}, () => ({kind: "scalar" as const})), implementation,
  });
  const reserveArray = vi.fn(() => { throw new Error("Allocation rejected"); });
  const args = Array.from({length: arity}, () => parse(tokenize("B1:C1")));
  expect(() => run(args, {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numberBackend), currentSheet: "S", numeric: numberBackend,
    getCellValue: () => null, getRangeValues: () => [[null, null]], resources: {reserveArray}}, evaluate))
    .toThrow("Allocation rejected");
  expect(reserveArray).toHaveBeenCalledExactlyOnceWith(1, 2);
  expect(implementation).not.toHaveBeenCalled();
});

it("reserves an array literal before evaluating any of its elements", () => {
  const parseFormulaLiteral = vi.fn(numberBackend.parseFormulaLiteral), reserveArray = vi.fn(() => {throw new Error("Allocation rejected");});
  const result = evaluate(parse(tokenize("{1,2;3,4}")), {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, {...numberBackend, parseFormulaLiteral}), currentSheet: "S", numeric: {...numberBackend, parseFormulaLiteral},
    getCellValue: () => null, getRangeValues: () => [], resources: {reserveArray}});
  expect(result).toBeInstanceOf(SpreadsheetError);
  expect(reserveArray).toHaveBeenCalledExactlyOnceWith(2, 2);
  expect(parseFormulaLiteral).not.toHaveBeenCalled();
});
