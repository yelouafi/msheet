import { SpreadsheetError, isError } from "@msheet/core/errors";
import { coerceToNumeric } from "./coercion";
import type { EvalContext } from "./eval-context";
import type { FormulaResult } from "./reference-value";

import {
  buildDateSerial,
  daysInMonth,
  excelDaysInMonth,
  getSerialDateParts,
  isSerialInDateRange,
} from "@msheet/core/temporal";

/** Whole-day Excel calendar value. Invalid dates carry NaN, preserving the
 * callers' existing #VALUE! / #NUM! conversion and range-loop behavior. */
export interface CalendarDate {
  readonly serial: number;
  readonly year: number;
  readonly month: number;
  readonly day: number;
}

export function getCalendarDate(serial: number): CalendarDate {
  const whole = Math.trunc(serial);
  const valid = isSerialInDateRange(whole) ? whole : NaN;
  const {year, month, day} = getSerialDateParts(valid);
  return {serial: valid, year, month, day};
}

export function buildCalendarDate(year: number, month: number, day: number): CalendarDate {
  return getCalendarDate(buildDateSerial(year, month, day));
}

function targetMonth(date: CalendarDate, months: number): {year: number; month: number} {
  const month0 = date.month - 1 + months;
  return {
    year: date.year + Math.floor(month0 / 12),
    month: ((month0 % 12) + 12) % 12 + 1,
  };
}

/** Month rolls clamp once on the real Gregorian calendar; day zero overflows. */
export function addCalendarMonths(date: CalendarDate, months: number): CalendarDate {
  const {year, month} = targetMonth(date, months);
  return buildCalendarDate(year, month, Math.min(date.day, daysInMonth(year, month)));
}

export function endOfCalendarMonth(date: CalendarDate, months: number): CalendarDate {
  const {year, month} = targetMonth(date, months);
  return buildCalendarDate(year, month, daysInMonth(year, month));
}

export function differenceInSerialDays(start: CalendarDate, end: CalendarDate): number {
  return end.serial - start.serial;
}

function getSerialNumberArg(
  value: FormulaResult,
  ctx: EvalContext,
): number | SpreadsheetError {
  const numeric = coerceToNumeric(value, ctx);
  if (isError(numeric)) return numeric;
  return ctx.numeric.toApproxNumber(numeric);
}

export function getWholeDateSerialArg(
  value: FormulaResult,
  ctx: EvalContext,
): number | SpreadsheetError {
  const serial = getSerialNumberArg(value, ctx);
  if (isError(serial)) return serial;
  return Math.trunc(serial);
}

function isLeapYear(year: number): boolean {
  return (year % 4 === 0 && year % 100 !== 0) || year % 400 === 0;
}

type FebruaryRule = "excel" | "real";

function isLastDayOfFebruary(date: CalendarDate, rule: FebruaryRule): boolean {
  return date.month === 2 && date.day === (
    rule === "excel" ? excelDaysInMonth(date.year, 2) : daysInMonth(date.year, 2)
  );
}

function hasLeapDayBetween(start: CalendarDate, end: CalendarDate): boolean {
  const startYear = start.year;
  const startYearMarch = buildCalendarDate(startYear, 3, 1);
  if (
    isLeapYear(startYear)
    && start.serial < startYearMarch.serial
    && end.serial >= startYearMarch.serial
  ) {
    return true;
  }

  const endYear = end.year;
  const endYearMarch = buildCalendarDate(endYear, 3, 1);
  return (
    isLeapYear(endYear)
    && end.serial >= endYearMarch.serial
    && start.serial < endYearMarch.serial
  );
}

function getActualActualYearFraction(start: CalendarDate, end: CalendarDate): number {
  const startYear = start.year;
  const endYear = end.year;
  const startMonth = start.month;
  const endMonth = end.month;
  const startDay = start.day;
  const endDay = end.day;
  const dayCount = differenceInSerialDays(start, end);

  if (
    startYear === endYear
    || (startYear + 1 === endYear && (
      startMonth > endMonth
      || (startMonth === endMonth && startDay >= endDay)
    ))
  ) {
    let yearLength = 365;
    if (
      (startYear === endYear && isLeapYear(startYear))
      || hasLeapDayBetween(start, end)
      || (endMonth === 2 && endDay === 29 && isLeapYear(endYear))
    ) {
      yearLength = 366;
    }
    return dayCount / yearLength;
  }

  // HEAD's Date-based average failed when either January boundary was outside
  // the host range. Preserve NaN so each caller keeps its existing error type.
  if (
    !isSerialInDateRange(buildDateSerial(startYear, 1, 1))
    || !isSerialInDateRange(buildDateSerial(endYear + 1, 1, 1))
  ) {
    return NaN;
  }

  const yearSpan = (endYear - startYear) + 1;
  let spanDays = 0;
  for (let year = startYear; year <= endYear; year += 1) {
    spanDays += isLeapYear(year) ? 366 : 365;
  }
  return dayCount / (spanDays / yearSpan);
}

/** Worksheet DAYS360 uses Excel February and omits the both-end-February
 * clause. Add-in YEARFRAC and coupons use real February and retain it. */
export function getUsThirty360DayCount(
  start: CalendarDate,
  end: CalendarDate,
  februaryRule: FebruaryRule,
): number {
  let startDay = start.day;
  const startMonth = start.month;
  const startYear = start.year;
  let endDay = end.day;
  let endMonth = end.month;
  let endYear = end.year;

  if (isLastDayOfFebruary(start, februaryRule)) {
    startDay = 30;
  }
  if (startDay === 31) {
    startDay = 30;
  }

  if (februaryRule === "real" && isLastDayOfFebruary(end, februaryRule) && isLastDayOfFebruary(start, februaryRule)) {
    endDay = 30;
  }

  // COUP-EOM rule 2: the real-February variant tests the original start day,
  // before February's last day was promoted to 30 (Excel probe ordering).
  if (endDay === 31 && februaryRule === "real") {
    if (start.day >= 30) endDay = 30;
  } else if (endDay === 31) {
    if (startDay < 30) {
      endDay = 1;
      endMonth += 1;
      if (endMonth === 13) {
        endMonth = 1;
        endYear += 1;
      }
    } else {
      endDay = 30;
    }
  }

  return (
    ((endYear - startYear) * 360)
    + ((endMonth - startMonth) * 30)
    + (endDay - startDay)
  );
}

export function getEuropeanThirty360DayCount(start: CalendarDate, end: CalendarDate): number {
  const startDay = Math.min(start.day, 30);
  const endDay = Math.min(end.day, 30);
  const startMonth = start.month;
  const endMonth = end.month;
  const startYear = start.year;
  const endYear = end.year;
  return (
    ((endYear - startYear) * 360)
    + ((endMonth - startMonth) * 30)
    + (endDay - startDay)
  );
}

export function getYearFraction(start: CalendarDate, end: CalendarDate, basis: number): number {
  const dayCount = differenceInSerialDays(start, end);
  switch (basis) {
    case 0:
      return getUsThirty360DayCount(start, end, "real") / 360;
    case 1:
      return getActualActualYearFraction(start, end);
    case 2:
      return dayCount / 360;
    case 3:
      return dayCount / 365;
    case 4:
      return getEuropeanThirty360DayCount(start, end) / 360;
    default:
      return dayCount / 360;
  }
}
