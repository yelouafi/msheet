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

const registry = createFormulaFunctionRegistry([FORMULA_FUNCTION_PACK]);
function run(formula: string, random?: () => number) {
  return evaluate(parse(tokenize(formula), {functionRegistry: registry}), {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numberBackend),
    currentSheet: "S", numeric: numberBackend, functionRegistry: registry, random,
    getCellValue: () => null, getRangeValues: () => [],
  });
}

it.each([
  ["RAND()", 0, 0], ["RAND()", 0.75, 0.75],
  ["RANDBETWEEN(-2,2)", 0, -2], ["RANDBETWEEN(-2,2)", 0.999, 2],
] as const)("uses the supplied entropy for %s at %s", (formula, draw, expected) => {
  const random = vi.fn(() => draw);
  const ambient = vi.spyOn(Math, "random").mockImplementation(() => {throw new Error("Ambient entropy accessed");});
  try {
    expect(run(formula, random)).toEqual(numberBackend.fromNumber(expected));
    expect(random).toHaveBeenCalledTimes(1);
    expect(ambient).not.toHaveBeenCalled();
  } finally {ambient.mockRestore();}
});

it("consumes independent draws in expression evaluation order", () => {
  const random = vi.fn().mockReturnValueOnce(0.2).mockReturnValueOnce(0.7);
  expect(run("RAND()*10+RAND()", random)).toEqual(numberBackend.fromNumber(2.7));
  expect(random).toHaveBeenCalledTimes(2);
});

it("validates integer bounds before consuming entropy", () => {
  const random = vi.fn(() => 0.5);
  expect(run("RANDBETWEEN(2,1)", random)).toBeInstanceOf(SpreadsheetError);
  expect(random).not.toHaveBeenCalled();
});

it("preserves ambient randomness when no host source is supplied", () => {
  const ambient = vi.spyOn(Math, "random").mockReturnValue(0.25);
  try {
    expect(run("RAND()")).toEqual(numberBackend.fromNumber(0.25));
    expect(run("RANDBETWEEN(1,4)")).toEqual(numberBackend.fromNumber(2));
    expect(ambient).toHaveBeenCalledTimes(2);
  } finally {ambient.mockRestore();}
});
