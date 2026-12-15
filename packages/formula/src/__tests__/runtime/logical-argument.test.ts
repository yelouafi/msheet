import {captureEvaluationClock} from "@msheet/core/temporal";
import {resolveValueConversion} from "../../coercion";
import {expect, it} from "vitest";
import {numberBackend} from "@msheet/core/numeric";
import {ErrorType, SpreadsheetError} from "@msheet/core/errors";
import {getLogicalValueArg} from "../../grid-runtime";
import {createArrayValue} from "../../reference-value";
import {parse} from "../../parser";
import {tokenize} from "../../tokenizer";

it("coerces logical arguments including top-left errors while retaining omitted defaults", () => {
  const ctx = {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numberBackend), numeric: numberBackend, currentSheet: "S", getCellValue: () => null, getRangeValues: () => []};
  const node = parse(tokenize('"TRUE"'));
  const error = new SpreadsheetError(ErrorType.NA);
  expect(getLogicalValueArg(undefined, ctx, () => error, true)).toBe(true);
  expect(getLogicalValueArg(node, ctx, () => "FALSE", true)).toBe(false);
  expect(getLogicalValueArg(node, ctx, () => "", true)).toEqual(new SpreadsheetError(ErrorType.VALUE));
  expect(getLogicalValueArg(node, ctx, () => error, false)).toBe(error);
  expect(getLogicalValueArg(node, ctx, () => createArrayValue({height: 1, width: 2, values: [[error, true]]}), false)).toBe(error);
});
