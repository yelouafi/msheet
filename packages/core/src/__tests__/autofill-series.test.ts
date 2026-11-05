import {expect, it} from "vitest";
import {numberBackend} from "../numeric";
import {parseSeriesInput, isArithmeticSeries, formatSeriesValue} from "../autofill-series";
it("recognizes localized numbers and dates but excludes formula prefixes and blanks", () => {
  const options = [numberBackend, "fr-FR", "dmy", ",", " "] as const;
  expect(parseSeriesInput("1 234,50", ...options)).toMatchObject({kind: "number", value: {value: 1234.5}});
  expect(parseSeriesInput("12/03/2026", ...options)?.kind).toBe("date");
  for (const input of [undefined, "", "=1", "+1", "Label"]) expect(parseSeriesInput(input, ...options)).toBeNull();
});
it("uses full-lane arithmetic evidence and retains localized output", () => {
  const numbers = (values: number[]) => values.map(numberBackend.fromNumber);
  expect(isArithmeticSeries(numbers([1]), numberBackend)).toBe(false);
  expect(isArithmeticSeries(numbers([1, 3, 5]), numberBackend)).toBe(true);
  expect(isArithmeticSeries(numbers([1, 3, 6]), numberBackend)).toBe(false);
  expect(formatSeriesValue(numberBackend.fromNumber(3.5), numberBackend, "number", "fr-FR", "dmy", ",", " ")).toBe("3,5");
});

it.each([
  ["31.12.2022", {kind: "date", value: {kind: "number", value: 44926}}],
  ["1/2", null], ["2/2022", null], ["25:00", null], ["Feb-2", null],
] as const)("autofill retains input grammar for %s", (input, expected) => {
  expect(parseSeriesInput(input, numberBackend, "fr-FR", "dmy", ",", ".")).toEqual(expected);
});
