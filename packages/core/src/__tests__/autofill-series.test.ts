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
  ["1/2", null], ["2/2022", null], ["25:00", {kind: "time", value: {kind: "number", value: 25/24}}], ["Feb-2", null],
] as const)("autofill retains input grammar for %s", (input, expected) => {
  expect(parseSeriesInput(input, numberBackend, "fr-FR", "dmy", ",", ".")).toEqual(expected);
});


it('DUR-b autofill input carries durations, overflow and explicit fractional separators', () => {
  expect(parseSeriesInput('30:00', numberBackend, 'en-US')).toEqual({kind: 'time', value: {kind: 'number', value: 1.25}});
  expect(parseSeriesInput('1:75', numberBackend, 'en-US')).toEqual({kind: 'time', value: {kind: 'number', value: 0.09375}});
  expect(parseSeriesInput('12:30,5', numberBackend, 'en-US', 'mdy', ',')).toEqual({kind: 'time', value: {kind: 'number', value: 750.5/86400}});
  expect(parseSeriesInput('12:30.5', numberBackend, 'en-US', 'mdy', ',')).toBeNull();
});

it.each([
  [752.5/86400, 'time', 'en-US', '', '0:12:32.5'],
  [752.5/86400, 'time', 'fr-FR', '', '0:12:32,5'],
  [752.5/86400, 'time', 'en-US', ',', '0:12:32,5'],
  [32/24, 'time', 'en-US', '', '32:00:00'],
  [-36522 + 45015.5/86400, 'date-time', 'en-US', '', '1/2/1800 12:30:15.5'],
] as const)('DUR-b series reconstructs stored %s %s in %s with separator %s', (value, kind, locale, decimalSeparator, expected) => {
  expect(formatSeriesValue(numberBackend.fromNumber(value), numberBackend, kind, locale, 'mdy', decimalSeparator)).toBe(expected);
  expect(parseSeriesInput(expected, numberBackend, locale, 'mdy', decimalSeparator))
    .toEqual({kind, value: {kind: 'number', value}});
});

it.each([[0, '12/31/1899'], [1, '1/1/1900'], [60, '2/29/1900'], [-1, '12/30/1899']] as const)
('autofill reconstruction reparses serial %s', (value, expected) => {
  expect(formatSeriesValue(numberBackend.fromNumber(value), numberBackend, 'date', 'en-US')).toBe(expected);
  expect(parseSeriesInput(expected, numberBackend, 'en-US')).toEqual({kind: 'date', value: {kind: 'number', value}});
});
