import {expect, it} from "vitest";
import {numberBackend} from "@msheet/core/numeric";
import {createArrayValue} from "@msheet/formula/reference-value";
import type {EvalContext} from "@msheet/formula/eval-context";
import {MATH_FUNCTIONS} from "../math";

const ctx: EvalContext = {currentSheet: "S", numeric: numberBackend, getCellValue: () => null, getRangeValues: () => []};
const value = (number: number) => numberBackend.fromNumber(number);
const arg = (number: number) => ({omitted: false, evaluate: () => value(number)});

it("exposes the captured ABS and ROUND vectorized semantics to executable calls", () => {
  const abs = MATH_FUNCTIONS.find(definition => definition.id === "abs");
  const round = MATH_FUNCTIONS.find(definition => definition.id === "round");
  if (!abs?.compiledCall || !round?.compiledCall) throw Error("Missing executable math calls");
  expect(abs.compiledCall.implementation).toBe(abs.impl);
  expect(round.compiledCall.implementation).toBe(round.impl);
  expect(MATH_FUNCTIONS.find(definition => definition.id === "acos")?.compiledCall).toBeUndefined();
  expect(abs.compiledCall.execute([arg(-2)], ctx)).toEqual(value(2));
  expect(round.compiledCall.execute([arg(2.49)], ctx)).toEqual(value(2));
  expect(round.compiledCall.execute([arg(2.49), arg(1)], ctx)).toEqual(value(2.5));
  const array = createArrayValue({height: 2, width: 1, values: [[value(-2)], [value(4)]]});
  expect(abs.compiledCall.execute([{omitted: false, evaluate: () => array}], ctx)).toEqual(
    createArrayValue({height: 2, width: 1, values: [[value(2)], [value(4)]]}),
  );
});
