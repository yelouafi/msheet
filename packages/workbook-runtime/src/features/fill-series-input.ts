import type {ParsedSeriesInput} from "@msheet/core/autofill-series";
import {getCellTemporalKind} from "@msheet/formula";
import {numberBackend, type NumericBackend} from "@msheet/core/numeric";
import {buildDateSerial, excelDaysInMonth, getSerialDateParts, getSerialWeekday as serialWeekday, parseTemporalInput} from "@msheet/core/temporal";
import type {DateOrderPreference} from "@msheet/core/temporal";
import type {CalculationBudget} from "../model/calculation-limits";

export interface FillSeriesOptions {
  readonly seriesType: "number" | "date" | "weekday" | "month" | "text-number";
  readonly step: number;
  readonly stopValue?: number | string;
}
/** The caller supplies the settled numeric value, including formula results.
 * The effective display format determines calendar series eligibility. */
export interface FillSeriesSeed {
  readonly input: string;
  readonly numericValue: number | null;
  readonly displayFormat?: string;
}

/** One target's exact numeric series value or text-number input; null leaves it untouched.
 * Distances are positive in every fill direction and exclude the source edge. */
export function readFillSeriesInput(seed: FillSeriesSeed, distance: number, options: FillSeriesOptions,
  settings: {readonly locale: string; readonly dateOrderPreference: DateOrderPreference; readonly decimalSeparator?: string}, budget: CalculationBudget, numericBackend: NumericBackend = numberBackend): string | ParsedSeriesInput | null {
  if (!Number.isSafeInteger(distance) || distance < 1) throw new TypeError("Fill series distance must be a positive safe integer.");
  budget.charge("maxExpressionSteps", 1);
  if (!Number.isFinite(options.step) || options.step === 0) return null;
  const offset = options.step * distance;
  if (!Number.isFinite(offset)) return null;
  const temporal = options.seriesType === "date" || options.seriesType === "weekday" || options.seriesType === "month";
  if (temporal && (!Number.isSafeInteger(options.step) || !Number.isSafeInteger(offset))) return null;
  const stopInput = options.stopValue;
  if (typeof stopInput === "string") budget.charge("maxExpressionSteps", stopInput.length);
  const stop = temporal && typeof stopInput === "string"
    ? (stopInput.trim() === "" ? null : parseTemporalInput(stopInput, settings.locale, settings.dateOrderPreference, {grammar: "input", decimalSeparator: settings.decimalSeparator})?.serialNumber ?? null)
    : Number(stopInput ?? NaN);
  const exceedsStop = (value: number) => stop !== null && Number.isFinite(stop)
    && (options.step > 0 ? value > stop : value < stop);
  if (options.seriesType === "text-number") {
    // Locate the final digit run with a backwards scan, avoiding regex backtracking.
    budget.charge("maxExpressionSteps", seed.input.length);
    const span = readTextNumberSpan(seed.input);
    if (!span) return null;
    const {start, end} = span;
    const value = Number(seed.input.slice(start, end)) + offset;
    if (!Number.isFinite(value) || exceedsStop(value)) return null;
    budget.charge("maxExpressionSteps", seed.input.length + 32);
    return `${seed.input.slice(0, start)}${value < 0 ? "-" : ""}${Math.abs(Math.trunc(value)).toString().padStart(end - start, "0")}${seed.input.slice(end)}`;
  }
  const start = seed.numericValue;
  if (start === null || !Number.isFinite(start)) return null;
  if (options.seriesType === "number") {
    const value = start + offset;
    return Number.isFinite(value) && !exceedsStop(value)
      ? {kind: "number", value: numericBackend.fromNumber(value)} : null;
  }
  if (!temporal) throw new TypeError("Unknown fill series type.");
  const temporalKind = getCellTemporalKind({value: numericBackend.fromNumber(start), format: {displayFormat: seed.displayFormat}});
  if (!temporalKind || temporalKind === "time" || !getValidSerialDateParts(start)) return null;
  const value = options.seriesType === "month" ? addMonths(start, offset)
    : options.seriesType === "weekday" ? addWeekdays(start, offset) : start + offset;
  return value !== null && getValidSerialDateParts(value) && !exceedsStop(value)
    ? {kind: temporalKind, value: numericBackend.fromNumber(value)} : null;
}

function getValidSerialDateParts(serial: number): {
  year: number;
  month: number;
  day: number;
} | null {
  // Validate calendar parts below: this also rejects non-finite/out-of-range serials.
  const { year, month, day } = getSerialDateParts(Math.floor(serial));
  if (
    !Number.isInteger(year)
    || !Number.isInteger(month)
    || !Number.isInteger(day)
    || year < 100
    || year > 9_999
    || month < 1
    || month > 12
    || day < 0
    || day > 31
  ) {
    return null;
  }
  return { year, month, day };
}

function getSerialWeekday(serial: number): number | null {
  const parts = getValidSerialDateParts(serial);
  if (!parts) return null;
  return serialWeekday(serial);
}

function addWeekdays(serial: number, count: number): number | null {
  if (!Number.isSafeInteger(count) || getValidSerialDateParts(serial) === null) return null;
  if (count === 0) return serial;
  const sign = Math.sign(count);
  let remaining = Math.abs(count);
  let result = serial;

  // Move a weekend source onto the first counted business day. This loop is
  // bounded to two iterations; all complete work weeks are then skipped in
  // one arithmetic operation.
  let weekday = getSerialWeekday(result);
  while (remaining > 0 && (weekday === 0 || weekday === 6)) {
    result += sign;
    weekday = getSerialWeekday(result);
    if (weekday === null) return null;
    if (weekday !== 0 && weekday !== 6) remaining -= 1;
  }

  const completeWeeks = Math.floor(remaining / 5);
  result += completeWeeks * 7 * sign;
  remaining %= 5;

  // At most four business days remain, plus a weekend crossing.
  while (remaining > 0) {
    result += sign;
    weekday = getSerialWeekday(result);
    if (weekday === null) return null;
    if (weekday !== 0 && weekday !== 6) remaining -= 1;
  }
  return getValidSerialDateParts(result) ? result : null;
}

function addMonths(serial: number, count: number): number | null {
  if (!Number.isSafeInteger(count)) return null;
  const parts = getValidSerialDateParts(serial);
  if (!parts) return null;
  // Excel treats the fictitious leap-day origin as March 0 for month steps.
  if (Math.floor(serial) === 60) {
    const result = buildDateSerial(1900, 3 + count, 0) + (serial - Math.floor(serial));
    return getValidSerialDateParts(result) ? result : null;
  }
  const { year, month, day } = parts;
  const monthIndex = (year * 12) + (month - 1) + Math.trunc(count);
  if (!Number.isSafeInteger(monthIndex)) return null;
  const nextYear = Math.floor(monthIndex / 12);
  const nextMonthIndex = ((monthIndex % 12) + 12) % 12;
  if (nextYear < 100 || nextYear > 9_999) return null;
  const lastDay = excelDaysInMonth(nextYear, nextMonthIndex + 1);
  const result = buildDateSerial(nextYear, nextMonthIndex + 1, Math.min(day, lastDay)) + (serial - Math.floor(serial));
  return getValidSerialDateParts(result) ? result : null;
}


/** Final number span, shared with rich-text rewriting (input may have an apostrophe). */
export function readTextNumberSpan(input: string): {start: number; end: number} | undefined {
  const digit = (index: number) => input.charCodeAt(index) >= 48 && input.charCodeAt(index) <= 57;
  let end = input.length;
  while (end > 0 && !digit(end - 1)) end--;
  if (end === 0) return undefined;
  let start = end;
  while (start > 0 && digit(start - 1)) start--;
  return {start, end};
}
