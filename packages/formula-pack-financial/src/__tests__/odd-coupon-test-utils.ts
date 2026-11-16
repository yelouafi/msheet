import {expect} from "vitest";
import {isError} from "@msheet/core/errors";
import {numberBackend, isNumericValue, numericToApproxNumber} from "@msheet/core/numeric";
import {captureEvaluationClock} from "@msheet/core/temporal";
import {resolveValueConversion} from "@msheet/formula/coercion";
import {evaluate} from "@msheet/formula/evaluator";
import {parse} from "@msheet/formula/parser";
import {createFormulaFunctionRegistry} from "@msheet/formula/function-registry";
import {FORMULA_FUNCTION_PACK as DATE_PACK} from "@msheet/formula-pack-date";
import {FORMULA_FUNCTION_PACK as LOGICAL_PACK} from "@msheet/formula-pack-logical";
import {tokenize} from "./harness";
import {FORMULA_FUNCTION_PACK} from "../index";

const registry = createFormulaFunctionRegistry([FORMULA_FUNCTION_PACK, DATE_PACK, LOGICAL_PACK]);
const context = {
  clock: captureEvaluationClock(new Date("2026-11-15T12:00:00Z")),
  conversion: resolveValueConversion({locale: "en-US"}, numberBackend),
  currentSheet: "S", numeric: numberBackend, functionRegistry: registry,
  getCellValue: () => null, getRangeValues: () => [],
};

export function value(formula: string): number | string {
  const result = evaluate(parse(tokenize(formula.replace(/^=/, "")), {functionRegistry: registry}), context);
  if (isNumericValue(result)) return numericToApproxNumber(result);
  if (isError(result)) return result.type;
  throw new Error(`${formula}: unexpected ${String(result)}`);
}

export function matches(actual: number | string, excel: number | string): boolean {
  return typeof actual === "number" && typeof excel === "number"
    ? Math.abs(actual - excel) <= 1e-6 * Math.max(1, Math.abs(excel))
    : actual === excel;
}

export function expectOddCouponExcel(formula: string, excel: number | string): void {
  const actual = value(formula);
  expect(matches(actual, excel), `${formula}: expected ${excel}, got ${actual}`).toBe(true);
}
