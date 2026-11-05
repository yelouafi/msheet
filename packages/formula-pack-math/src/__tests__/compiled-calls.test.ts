import {captureEvaluationClock} from "@msheet/core/temporal";
import {resolveValueConversion} from "@msheet/formula/coercion";
import {expect, it} from "vitest";
import {numberBackend} from "@msheet/core/numeric";
import {ErrorType, SpreadsheetError} from "@msheet/core/errors";
import {createArrayValue} from "@msheet/formula/reference-value";
import type {EvalContext} from "@msheet/formula/eval-context";
import {MATH_FUNCTIONS} from "../math";

const ctx: EvalContext = {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numberBackend), currentSheet: "S", numeric: numberBackend, getCellValue: () => null, getRangeValues: () => []};
const value = (number: number) => numberBackend.fromNumber(number);
const arg = (number: number) => ({omitted: false, evaluate: () => value(number)});

it("exposes the captured ABS and ROUND vectorized semantics to executable calls", () => {
  const abs = MATH_FUNCTIONS.find(definition => definition.id === "abs");
  const round = MATH_FUNCTIONS.find(definition => definition.id === "round");
  if (!abs?.compiledCall || !round?.compiledCall) throw Error("Missing executable math calls");
  expect(abs.compiledCall.implementation).toBe(abs.impl);
  expect(round.compiledCall.implementation).toBe(round.impl);
  expect(MATH_FUNCTIONS.find(definition => definition.id === "acos")?.compiledCall?.implementation)
    .toBe(MATH_FUNCTIONS.find(definition => definition.id === "acos")?.impl);
  expect(abs.compiledCall.execute([arg(-2)], ctx)).toEqual(value(2));
  expect(round.compiledCall.execute([arg(2.49)], ctx)).toEqual(value(2));
  expect(round.compiledCall.execute([arg(2.49), arg(1)], ctx)).toEqual(value(2.5));
  const array = createArrayValue({height: 2, width: 1, values: [[value(-2)], [value(4)]]});
  expect(abs.compiledCall.execute([{omitted: false, evaluate: () => array}], ctx)).toEqual(
    createArrayValue({height: 2, width: 1, values: [[value(2)], [value(4)]]}),
  );
});

it("shares SQRT coercion and MOD divisor semantics with the vectorized runner", () => {
  const sqrt = MATH_FUNCTIONS.find(definition => definition.id === "sqrt");
  const mod = MATH_FUNCTIONS.find(definition => definition.id === "mod");
  if (!sqrt?.compiledCall || !mod?.compiledCall) throw Error("Missing executable math calls");
  expect(sqrt.compiledCall.implementation).toBe(sqrt.impl);
  expect(mod.compiledCall.implementation).toBe(mod.impl);
  expect(sqrt.compiledCall.execute([{omitted: false, evaluate: () => "9"}], ctx)).toEqual(value(3));
  expect(sqrt.compiledCall.execute([arg(-1)], ctx)).toMatchObject({type: ErrorType.NUM});
  expect(mod.compiledCall.execute([arg(-3), arg(2)], ctx)).toEqual(value(1));
  expect(mod.compiledCall.execute([arg(3), arg(-2)], ctx)).toEqual(value(-1));
  expect(mod.compiledCall.execute([arg(3), arg(0)], ctx)).toMatchObject({type: ErrorType.DIV0});
  const reads: number[] = [];
  const leftError = new SpreadsheetError(ErrorType.REF);
  expect(mod.compiledCall.execute([
    {omitted: false, evaluate: () => {reads.push(0); return leftError;}},
    {omitted: false, evaluate: () => {reads.push(1); return value(2);}},
  ], ctx)).toBe(leftError);
  expect(reads).toEqual([0, 1]);
});
