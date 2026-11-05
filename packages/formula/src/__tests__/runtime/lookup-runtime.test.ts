import {captureEvaluationClock} from "@msheet/core/temporal";
import {resolveValueConversion} from "../../coercion";
import {expect, it} from "vitest";
import {numberBackend} from "@msheet/core/numeric";
import {isError} from "@msheet/core/errors";
import {getScalarMatchMode, findMatchIndex} from "../../lookup-runtime";

it("keeps MATCH text zero numeric after logical lookup flags migrate", () => {
  const ctx = {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numberBackend), numeric: numberBackend, currentSheet: "S", getCellValue: () => null, getRangeValues: () => []};
  // Excel loc11: MATCH(2.5,A3,"0") = 1; the lookup runtime returns a zero-based index.
  const mode = getScalarMatchMode("0", ctx);
  expect(mode).toBe(0);
  if (isError(mode)) throw mode;
  const vector = [numberBackend.fromNumber(2.5)];
  expect(vector).toHaveLength(1);
  expect(findMatchIndex(numberBackend.fromNumber(2.5), vector, mode, ctx)).toBe(0);
});
