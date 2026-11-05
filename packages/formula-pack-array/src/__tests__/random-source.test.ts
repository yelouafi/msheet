import {captureEvaluationClock} from "@msheet/core/temporal";
import {resolveValueConversion} from "@msheet/formula/coercion";
import { expect, it, vi } from "vitest";
import { numberBackend } from "@msheet/core/numeric";
import { SpreadsheetError } from "@msheet/core/errors";
import { evaluate } from "@msheet/formula/evaluator";
import { parse } from "@msheet/formula/parser";
import { tokenize } from "@msheet/formula/test-utils/conformity";
import { isArrayLikeValue } from "@msheet/formula/reference-value";
import { createFormulaFunctionRegistry } from "@msheet/formula/function-registry";
import { FORMULA_FUNCTION_PACK } from "../index";

const registry = createFormulaFunctionRegistry([FORMULA_FUNCTION_PACK]);
function run(formula: string, random?: () => number, reserveArray?: (height: number, width: number) => void) {
  return evaluate(parse(tokenize(formula), {functionRegistry: registry}), {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numberBackend),
    currentSheet: "S", numeric: numberBackend, functionRegistry: registry, random,
    getCellValue: () => null, getRangeValues: () => [], resources: {reserveArray},
  });
}

it.each([
  ["RANDARRAY(2,2,0,10)", [[0, 2.5], [5, 9.99]]],
  ["RANDARRAY(2,2,-2,2,TRUE)", [[-2, -1], [0, 2]]],
] as const)("uses a host stream in row order for %s", (formula, expected) => {
  const random = vi.fn().mockReturnValueOnce(0).mockReturnValueOnce(0.25).mockReturnValueOnce(0.5).mockReturnValueOnce(0.999);
  const ambient = vi.spyOn(Math, "random").mockImplementation(() => {throw new Error("Ambient entropy accessed");});
  try {
    const result = run(formula, random);
    expect(isArrayLikeValue(result)).toBe(true);
    if (!isArrayLikeValue(result)) throw new Error("Expected array");
    expect(result.values).toEqual(expected.map(row => row.map(value => numberBackend.fromNumber(value))));
    expect(random).toHaveBeenCalledTimes(4);
    expect(ambient).not.toHaveBeenCalled();
  } finally {ambient.mockRestore();}
});

it("rejects allocation before consuming the host stream", () => {
  const random = vi.fn(() => 0.5), reserveArray = vi.fn(() => {throw new Error("Allocation rejected");});
  expect(run("RANDARRAY(2,2)", random, reserveArray)).toBeInstanceOf(SpreadsheetError);
  expect(reserveArray).toHaveBeenCalledExactlyOnceWith(2, 2);
  expect(random).not.toHaveBeenCalled();
});

it.each([
  ['RANDARRAY(1,1,0,10,"TRUE")', [[2]]],
  ['RANDARRAY(1,1,0,10,"FALSE")', [[2.3645552527159452]]],
] as const)("selects whole versus fractional output with logical text: %s", (formula, expected) => {
  let seed = 1;
  const random = () => {
    seed = (Math.imul(seed, 1664525) + 1013904223) >>> 0;
    return seed / 0x100000000;
  };
  const result = run(formula, random);
  expect(isArrayLikeValue(result)).toBe(true);
  if (!isArrayLikeValue(result)) throw new Error("Expected array");
  expect(result.values).toEqual(expected.map(row => row.map(value => numberBackend.fromNumber(value))));
});

it("rejects invalid bounds before consuming the host stream", () => {
  const random = vi.fn(() => 0.5);
  expect(run("RANDARRAY(2,2,3,1)", random)).toBeInstanceOf(SpreadsheetError);
  expect(random).not.toHaveBeenCalled();
});

it("preserves ambient randomness for callers without a supplied source", () => {
  const ambient = vi.spyOn(Math, "random").mockReturnValue(0.25);
  try {
    const result = run("RANDARRAY(1,2)");
    expect(isArrayLikeValue(result)).toBe(true);
    if (!isArrayLikeValue(result)) throw new Error("Expected array");
    expect(result.values).toEqual([[numberBackend.fromNumber(0.25), numberBackend.fromNumber(0.25)]]);
    expect(ambient).toHaveBeenCalledTimes(2);
  } finally {ambient.mockRestore();}
});
