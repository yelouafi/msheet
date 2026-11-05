import {captureEvaluationClock} from "@msheet/core/temporal";
import {resolveValueConversion} from "../../coercion";
import { describe, expect, it } from "vitest";
import { ErrorType, SpreadsheetError } from "@msheet/core/errors";
import { numberBackend } from "@msheet/core/numeric";
import {
  coerceScalarToLogical,
  coerceToLogical,
  coerceScalarToNumeric,
  coerceScalarToText,
  coerceToNumeric,
  coerceToText,
  isRuleFormulaResultTruthy,
} from "../../coercion";
import { createArrayValue, createReferenceValue } from "../../reference-value";

function unwrapNumericResult(
  value: ReturnType<typeof coerceScalarToNumeric> | ReturnType<typeof coerceToNumeric>,
): number {
  if (value instanceof SpreadsheetError) {
    throw new Error(`Expected numeric result, got ${value.type}`);
  }
  return numberBackend.toApproxNumber(value);
}

describe("formula coercion helpers", () => {
  it("coerces scalar cell values without going through array semantics", () => {
    const error = new SpreadsheetError(ErrorType.NA);

    expect(unwrapNumericResult(coerceScalarToNumeric("42", {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numberBackend)}))).toBe(42);
    expect(unwrapNumericResult(coerceScalarToNumeric(true, {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numberBackend)}))).toBe(1);
    expect(coerceScalarToNumeric("", {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numberBackend)})).toMatchObject({type: ErrorType.VALUE});
    expect(coerceScalarToNumeric(error, {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numberBackend)})).toBe(error);

    expect(coerceScalarToText(numberBackend.fromNumber(12.5), {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numberBackend)})).toBe("12.5");
    expect(coerceScalarToText(false, {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numberBackend)})).toBe("FALSE");
    expect(coerceScalarToText(error, {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numberBackend)})).toBe("#N/A");

    expect(isRuleFormulaResultTruthy(numberBackend.fromNumber(2), numberBackend)).toBe(true);
    expect(isRuleFormulaResultTruthy("", numberBackend)).toBe(false);
    expect(isRuleFormulaResultTruthy(error, numberBackend)).toBe(true);
  });

  it("keeps formula-result numeric coercion strict for non-1x1 arrays", () => {
    const array = createArrayValue({
      height: 2,
      width: 1,
      values: [[numberBackend.fromNumber(1)], [numberBackend.fromNumber(2)]],
    });
    const scalarArray = createReferenceValue({
      sheet: "Sheet1",
      startRow: 0,
      startCol: 0,
      height: 1,
      width: 1,
      values: [[numberBackend.fromNumber(7)]],
    });

    const arrayResult = coerceToNumeric(array, {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numberBackend)});
    expect(arrayResult).toBeInstanceOf(SpreadsheetError);
    expect((arrayResult as SpreadsheetError).type).toBe(ErrorType.VALUE);
    expect(unwrapNumericResult(coerceToNumeric(scalarArray, {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numberBackend)}))).toBe(7);
  });

  it("keeps formula-result text and truthiness coercion on the top-left element", () => {
    const array = createArrayValue({
      height: 2,
      width: 1,
      values: [["top"], ["bottom"]],
    });
    const truthyArray = createReferenceValue({
      sheet: "Sheet1",
      startRow: 0,
      startCol: 0,
      height: 2,
      width: 1,
      values: [[null], [true]],
    });

    expect(coerceToText(array, {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numberBackend)})).toBe("top");
    expect(isRuleFormulaResultTruthy(truthyArray, numberBackend)).toBe(false);
  });
});

// Single-condition coercion is separate from CF/DV final-result truthiness.
describe("Excel logical coercion", () => {
  it.each([
    [null, false], [true, true], [false, false],
    [{kind: "number", value: 0}, false], [{kind: "number", value: 0.0001}, true],
    [{kind: "number", value: -1}, true],
    ["TRUE", true], ["true", true], ["FALSE", false], ["fAlSe", false],
  ] as const)("coerces %j to %s", (value, expected) => {
    expect(coerceScalarToLogical(value)).toBe(expected);
  });
  it.each(["", "a", "1", "0", "yes", " TRUE ", "2,5"])("rejects text %j", value => {
    expect(coerceScalarToLogical(value)).toEqual(new SpreadsheetError(ErrorType.VALUE));
  });
  it("takes only the top-left logical value and propagates scalar and top-left errors", () => {
    const error = new SpreadsheetError(ErrorType.NA);
    expect(coerceScalarToLogical(error)).toBe(error);
    expect(coerceToLogical(error)).toBe(error);
    expect(coerceToLogical(createArrayValue({height: 1, width: 2, values: [[error, true]]}))).toBe(error);
    expect(coerceToLogical(createArrayValue({height: 1, width: 2, values: [["FALSE", error]]}))).toBe(false);
    expect(coerceToLogical(createReferenceValue({sheet: "S", startRow: 0, startCol: 0,
      height: 2, width: 1, values: [["TRUE"], [false]]}))).toBe(true);
  });
});
