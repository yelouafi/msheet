import {captureEvaluationClock} from "@msheet/core/temporal";
import {resolveValueConversion} from "@msheet/formula/coercion";
import {expect, it} from "vitest";
import {numberBackend} from "@msheet/core/numeric";
import {ErrorType, SpreadsheetError} from "@msheet/core/errors";
import {createArrayValue} from "@msheet/formula/reference-value";
import type {EvalContext} from "@msheet/formula/eval-context";
import {INFORMATION_FUNCTIONS} from "../information";

const ctx: EvalContext = {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numberBackend), currentSheet: "S", numeric: numberBackend, getCellValue: () => null, getRangeValues: () => []};

it("executes ISNUMBER on error values without propagating them", () => {
  const isnumber = INFORMATION_FUNCTIONS.find(definition => definition.id === "isnumber");
  if (!isnumber?.compiledCall) throw Error("Missing executable ISNUMBER");
  expect(isnumber.compiledCall.implementation).toBe(isnumber.impl);
  expect(INFORMATION_FUNCTIONS.find(definition => definition.id === "iserror")?.compiledCall?.implementation)
    .toBe(INFORMATION_FUNCTIONS.find(definition => definition.id === "iserror")?.impl);
  const error = new SpreadsheetError(ErrorType.DIV0);
  expect(isnumber.compiledCall.execute([{omitted: false, evaluate: () => error}], ctx)).toBe(false);
  const array = createArrayValue({height: 2, width: 1, values: [[error], [numberBackend.fromNumber(2)]]});
  expect(isnumber.compiledCall.execute([{omitted: false, evaluate: () => array}], ctx)).toEqual(
    createArrayValue({height: 2, width: 1, values: [[false], [true]]}),
  );
});
