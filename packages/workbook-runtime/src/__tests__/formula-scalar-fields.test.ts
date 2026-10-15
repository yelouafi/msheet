import {expect, it} from "vitest";
import {ErrorType, SpreadsheetError} from "@msheet/core/errors";
import type {CellValue} from "@msheet/core/types";
import {storeValue, storeValueFields} from "../model/value";
import {storeFormulaScalarFields, storeFormulaScalarValue} from "../model/formula-value";
import {InitialCalculatedProjection} from "../internal/initial-calculated-projection";

it("shares domain scalar validation without accepting raw numbers or retaining boxed backend values", () => {
  class BackendNumber {readonly kind = "number"; constructor(public value: number) {}}
  const boxed = new BackendNumber(-0), projection = new InitialCalculatedProjection(null);
  expect(storeValueFields(boxed)).toEqual(["number", 0]); expect(Object.is(storeValue(boxed) && (storeValue(boxed) as {value: number}).value, -0)).toBe(false);
  projection.setScalar(0, 0, storeFormulaScalarFields(boxed)); boxed.value = 999;
  expect(projection.readScalar(0, 0)).toEqual({kind: "number", value: 0});
  const invalid = [undefined, 7, NaN, Infinity, {kind: "number", value: NaN}, {kind: "number", value: Infinity}, {kind: "number", value: "3"}, {kind: "other", value: 3}];
  for (const value of invalid) {
    expect(() => storeValueFields(value as CellValue)).toThrow(TypeError);
    expect(() => storeValue(value as CellValue)).toThrow(TypeError);
    expect(storeFormulaScalarFields(value as CellValue)).toEqual(["error", ErrorType.VALUE, undefined]);
    expect(storeFormulaScalarValue(value as CellValue)).toEqual({kind: "error", type: ErrorType.VALUE});
  }
});

it("preserves every domain error type and absent, empty and present messages", () => {
  for (const type of Object.values(ErrorType)) for (const message of [undefined, "", "detail"]) {
    const value = new SpreadsheetError(type, message);
    expect(storeValueFields(value)).toEqual(["error", type, value.message]);
    expect(storeFormulaScalarValue(value)).toEqual({kind: "error", type, ...(value.message === undefined ? {} : {message: value.message})});
    expect(Object.isFrozen(storeValue(value))).toBe(true);
  }
});

it("keeps invalid error and accessor exception precedence at the formula boundary", () => {
  const error = new SpreadsheetError(ErrorType.REF);
  Object.defineProperty(error, "type", {value: "invalid"});
  expect(() => storeValue(error)).toThrow("Invalid spreadsheet error.");
  expect(storeFormulaScalarFields(error)).toEqual(["error", ErrorType.VALUE, undefined]);
  const accessor = Object.defineProperty({kind: "other"}, "value", {get() {throw Error("must not read");}});
  expect(() => storeValue(accessor as CellValue)).toThrow("Invalid numeric value.");
  Object.defineProperty(accessor, "kind", {get() {throw Error("must not invoke");}});
  expect(() => storeValueFields(accessor as CellValue)).toThrow("Cell values cannot contain accessors.");
  expect(storeFormulaScalarFields(accessor as CellValue)).toEqual(["error", ErrorType.VALUE, undefined]);
});
