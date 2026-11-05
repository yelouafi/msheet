import {captureEvaluationClock} from "@msheet/core/temporal";
import {resolveValueConversion} from "@msheet/formula/coercion";
import {expect, it} from "vitest";
import {numberBackend} from "@msheet/core/numeric";
import {createArrayValue} from "@msheet/formula/reference-value";
import type {EvalContext} from "@msheet/formula/eval-context";
import {TEXT_FUNCTIONS} from "../text";

const ctx: EvalContext = {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numberBackend), currentSheet: "S", numeric: numberBackend, getCellValue: () => null, getRangeValues: () => []};

it("executes LEN through its captured Unicode and scalar-coercion implementation", () => {
  const len = TEXT_FUNCTIONS.find(definition => definition.id === "len");
  if (!len?.compiledCall) throw Error("Missing executable LEN");
  expect(len.compiledCall.implementation).toBe(len.impl);
  expect(TEXT_FUNCTIONS.find(definition => definition.id === "clean")?.compiledCall?.implementation)
    .toBe(TEXT_FUNCTIONS.find(definition => definition.id === "clean")?.impl);
  expect(len.compiledCall.execute([{omitted: false, evaluate: () => "😀"}], ctx)).toEqual(numberBackend.fromNumber(1));
  expect(len.compiledCall.execute([{omitted: false, evaluate: () => numberBackend.fromNumber(123)}], ctx)).toEqual(numberBackend.fromNumber(3));
  const array = createArrayValue({height: 2, width: 1, values: [["😀"], ["abc"]]});
  expect(len.compiledCall.execute([{omitted: false, evaluate: () => array}], ctx)).toEqual(
    createArrayValue({height: 2, width: 1, values: [[numberBackend.fromNumber(1)], [numberBackend.fromNumber(3)]]}),
  );
});
