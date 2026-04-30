import { describe, expect, it } from "vitest";
import { ErrorType, SpreadsheetError } from "@msheet/core/errors";
import { numberBackend } from "@msheet/core/numeric";
import {
  coerceScalarToNumeric,
  coerceScalarToText,
  coerceToNumeric,
  coerceToText,
  isTruthyCellValue,
  isTruthyValue,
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

    expect(unwrapNumericResult(coerceScalarToNumeric("42", numberBackend))).toBe(42);
    expect(unwrapNumericResult(coerceScalarToNumeric(true, numberBackend))).toBe(1);
    expect(unwrapNumericResult(coerceScalarToNumeric("", numberBackend))).toBe(0);
    expect(coerceScalarToNumeric(error, numberBackend)).toBe(error);

    expect(coerceScalarToText(numberBackend.fromNumber(12.5), numberBackend)).toBe("12.5");
    expect(coerceScalarToText(false, numberBackend)).toBe("FALSE");
    expect(coerceScalarToText(error, numberBackend)).toBe("#N/A");

    expect(isTruthyCellValue(numberBackend.fromNumber(2), numberBackend)).toBe(true);
    expect(isTruthyCellValue("", numberBackend)).toBe(false);
    expect(isTruthyCellValue(error, numberBackend)).toBe(true);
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

    const arrayResult = coerceToNumeric(array, numberBackend);
    expect(arrayResult).toBeInstanceOf(SpreadsheetError);
    expect((arrayResult as SpreadsheetError).type).toBe(ErrorType.VALUE);
    expect(unwrapNumericResult(coerceToNumeric(scalarArray, numberBackend))).toBe(7);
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

    expect(coerceToText(array, numberBackend)).toBe("top");
    expect(isTruthyValue(truthyArray, numberBackend)).toBe(false);
  });
});
