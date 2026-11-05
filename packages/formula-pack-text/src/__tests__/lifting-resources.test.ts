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

it.each(["VALUETOTEXT(B1:C1)", "TEXTBEFORE(B1:C1,\",\",1,0,0,\"\")", "REGEXEXTRACT(B1:C1,\".*\")", "REGEXREPLACE(B1:C1,\".*\",\"x\")", "REGEXTEST(B1:C1,\".*\")", "REGEXMATCH(B1:C1,\".*\")"])("reserves lifted output for %s", formula => {
  const registry = createFormulaFunctionRegistry([FORMULA_FUNCTION_PACK]);
  const reserveArray = vi.fn(() => { throw new Error("Allocation rejected"); });
  const result = evaluate(parse(tokenize(formula), {functionRegistry: registry}), {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numberBackend),
    currentSheet: "S", numeric: numberBackend, functionRegistry: registry,
    getCellValue: () => null, getRangeValues: () => [[null, null]], resources: {reserveArray},
  });
  expect(result).toBeInstanceOf(SpreadsheetError);
  expect(reserveArray).toHaveBeenCalledExactlyOnceWith(1, 2);
});
