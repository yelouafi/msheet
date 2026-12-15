import {expect, it} from "vitest";
import {buildDateSerial} from "@msheet/core/temporal";
import {readFillSeriesInput, type FillSeriesOptions, type FillSeriesSeed} from "../features/fill-series-input";
import {createCalculationBudget, resolveCalculationLimits} from "../model/calculation-limits";
const budget = () => createCalculationBudget(resolveCalculationLimits());
const settings = {locale: "en-US", dateOrderPreference: "browser" as const};
const number = (value: number): FillSeriesSeed => ({input: String(value), numericValue: value});
const date = (year: number, month: number, day: number): FillSeriesSeed => ({input: "date", numericValue: buildDateSerial(year, month, day), displayFormat: "m/d/yy"});
const read = (seed: FillSeriesSeed, distance: number, options: FillSeriesOptions) => readFillSeriesInput(seed, distance, options, settings, budget());
it("uses signed steps and inclusive stops for numeric series, including settled formula values", () => {
  const seed = {input: "=1+1", numericValue: 2};
  expect(read(seed, 3, {seriesType: "number", step: 0.5, stopValue: "3.5"})).toEqual({kind: "number", value: {kind: "number", value: 3.5}});
  expect(read(seed, 4, {seriesType: "number", step: 0.5, stopValue: "3.5"})).toBeNull();
  expect(read(seed, 2, {seriesType: "number", step: -2, stopValue: -2})).toEqual({kind: "number", value: {kind: "number", value: -2}});
  expect(read(seed, 3, {seriesType: "number", step: -2, stopValue: -2})).toBeNull();
  expect(read(number(Number.MAX_VALUE), 1, {seriesType: "number", step: Number.MAX_VALUE})).toBeNull();
});
it("retains text prefixes, suffixes and padding while incrementing the final digit run", () => {
  const seed = {input: "Batch12-009 units", numericValue: null};
  expect(read(seed, 3, {seriesType: "text-number", step: 1})).toBe("Batch12-012 units");
  expect(read(seed, 2, {seriesType: "text-number", step: -5})).toBe("Batch12--001 units");
  expect(read(seed, 3, {seriesType: "text-number", step: 1, stopValue: 11})).toBeNull();
  expect(read({input: "none", numericValue: null}, 1, {seriesType: "text-number", step: 1})).toBeNull();
});
it("anchors month-end fills to the original seed, including leap years and negative steps", () => {
  const options = {seriesType: "month" as const, step: 1};
  expect(read(date(2024, 1, 31), 1, options)).toEqual({kind: "date", value: {kind: "number", value: 45351}});
  expect(read(date(2024, 1, 31), 2, options)).toEqual({kind: "date", value: {kind: "number", value: 45382}});
  expect(read(date(2023, 3, 31), 1, {...options, step: -1})).toEqual({kind: "date", value: {kind: "number", value: 44985}});
});
it("counts business days from weekday and weekend seeds in both directions", () => {
  const options = {seriesType: "weekday" as const, step: 1};
  expect(read(date(2024, 1, 5), 1, options)).toEqual({kind: "date", value: {kind: "number", value: 45299}});
  expect(read(date(2024, 1, 6), 1, options)).toEqual({kind: "date", value: {kind: "number", value: 45299}});
  expect(read(date(2024, 1, 7), 1, {...options, step: -1})).toEqual({kind: "date", value: {kind: "number", value: 45296}});
  expect(read(date(2024, 1, 8), 5, {...options, step: -1})).toEqual({kind: "date", value: {kind: "number", value: 45292}});
  expect(read(date(2024, 1, 6), 6, options)).toEqual({kind: "date", value: {kind: "number", value: 45306}});
  expect(read(date(2024, 1, 8), 1000000, options)).toEqual({kind: "date", value: {kind: "number", value: 1445299}});
});
it("requires a calendar format, preserves fractional days and skips dates outside supported years", () => {
  const options = {seriesType: "date" as const, step: 1};
  expect(read(number(buildDateSerial(2024, 1, 1)), 1, options)).toBeNull();
  expect(read({...date(2024, 1, 1), displayFormat: "h:mm"}, 1, options)).toBeNull();
  expect(read({input: "45292.5", numericValue: 45292.5, displayFormat: "m/d/yy"}, 1, options))
    .toEqual({kind: "date", value: {kind: "number", value: 45293.5}});
  expect(read(date(9999, 12, 31), 1, options)).toBeNull();
  expect(read(date(100, 1, 1), 1, {...options, step: -1})).toBeNull();
  expect(read(date(2024, 1, 1), Number.MAX_SAFE_INTEGER, {seriesType: "weekday", step: 1})).toBeNull();
});
it("interprets temporal stops with workbook locale and includes the stopping date", () => {
  const options = {seriesType: "date" as const, step: 1, stopValue: "03/02/2024"};
  const seed = date(2024, 2, 1), french = {locale: "fr-FR", dateOrderPreference: "browser" as const};
  expect(readFillSeriesInput(seed, 2, options, french, budget())).toEqual({kind: "date", value: {kind: "number", value: 45325}});
  expect(readFillSeriesInput(seed, 3, options, french, budget())).toBeNull();
});
it("rejects source-edge distances and skips unusable steps", () => {
  for (const distance of [0, -1, 0.5, Infinity]) expect(() => read(number(1), distance, {seriesType: "number", step: 1})).toThrow("distance");
  for (const step of [0, Infinity, NaN]) expect(read(number(1), 1, {seriesType: "number", step})).toBeNull();
  expect(read(date(2024, 1, 1), 2, {seriesType: "date", step: 0.5})).toBeNull();
});
it("charges string processing before scanning or producing padded output", () => {
  const work = createCalculationBudget(resolveCalculationLimits({maxExpressionSteps: 10}));
  expect(() => readFillSeriesInput({input: "0".repeat(100000), numericValue: null}, 1,
    {seriesType: "text-number", step: 1}, settings, work)).toThrow("maxExpressionSteps");
});
it("matches a day-by-day calendar across every starting weekday and multiple week crossings", () => {
  for (let day = 1; day <= 7; day++) for (let count = -20; count <= 20; count++) {
    if (count === 0) continue;
    const expected = new Date(Date.UTC(2024, 0, day));
    let remaining = Math.abs(count);
    while (remaining > 0) {
      expected.setUTCDate(expected.getUTCDate() + Math.sign(count));
      if (expected.getUTCDay() !== 0 && expected.getUTCDay() !== 6) remaining--;
    }
    expect(read(date(2024, 1, day), Math.abs(count), {seriesType: "weekday", step: Math.sign(count)}))
      .toEqual({kind: "date", value: {kind: "number", value: expected.getTime() / 86400000 + 25569}});
  }
});

it("retains very large and small calculated numeric series values", () => {
 expect(read(number(0), 1, {seriesType: "number", step: 1E20})).toEqual({kind: "number", value: {kind: "number", value: 1e20}});
 expect(read(number(0), 1, {seriesType: "number", step: 1E-7})).toEqual({kind: "number", value: {kind: "number", value: 1e-7}});
});

it.each([
  ["31.12.2022", null], ["1/2", {kind: "date", value: {kind: "number", value: 46389}}], ["2/2022", {kind: "date", value: {kind: "number", value: 46389}}],
  ["25:00", null], ["Feb-2", {kind: "date", value: {kind: "number", value: 46389}}],
] as const)("fill stop retains input grammar for %s", (stopValue, expected) => {
  // Invalid stop text is ignored today; dot-date and duration stops are valid and exceeded.
  expect(readFillSeriesInput({input: "2027-01-01", numericValue: 46388, displayFormat: "m/d/yy"}, 1,
    {seriesType: "date", step: 1, stopValue}, {locale: "fr-FR", dateOrderPreference: "dmy"}, budget())).toEqual(expected);
});

it('DUR-b fractional date stops use the explicit workbook decimal separator', () => {
  const seed = {input: '45292.75', numericValue: 45292.75, displayFormat: 'm/d/yy h:mm'};
  const options = {seriesType: 'date' as const, step: 1};
  const customSettings = {...settings, decimalSeparator: ','};
  expect(readFillSeriesInput(seed, 1, {...options, stopValue: '1/2/2024 12:30:15,5'}, customSettings, budget())).toBeNull();
  expect(readFillSeriesInput(seed, 1, {...options, stopValue: '1/2/2024 12:30:15.5'}, customSettings, budget()))
    .toEqual({kind: 'date-time', value: {kind: 'number', value: 45293.75}});
});

it.each([
  [57, 'date', 1, [58, 59, 60, 61, 62]],
  [3, 'date', -1, [2, 1, 0, -1, -2]],
  [5, 'weekday', 1, [6, 9, 10, 11, 12, 13, 16]],
  [31, 'month', 1, [60, 91, 121, 152, 182]],
  [29, 'month', 1, [60, 89, 120, 150]],
  [60, 'month', 1, [91, 121, 152, 182, 213, 244, 274]],
  [2, 'month', 12, [368, 733]],
] as const)('Excel calendar series from %s by %s', (start, seriesType, step, expected) => {
  const seed = {input: String(start), numericValue: start, displayFormat: 'm/d/yyyy'};
  const actual = expected.map((_, index) => read(seed, index + 1, {seriesType, step}));
  expect(actual).toHaveLength(expected.length);
  expect(actual).toEqual(expected.map(value => ({kind: 'date', value: {kind: 'number', value}})));
});
