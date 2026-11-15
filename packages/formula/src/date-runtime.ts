import { SpreadsheetError, isError } from "@msheet/core/errors";
import { coerceToNumeric } from "./coercion";
import type { EvalContext } from "./eval-context";
import type { FormulaResult } from "./reference-value";

const MILLISECONDS_PER_DAY = 24 * 60 * 60 * 1000;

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

// EPOCH-b removes this private legacy calendar pair. Arithmetic/financial
// Date helpers must stay on the plain epoch in BOTH directions until then.
const LEGACY_EPOCH_UTC_MS = Date.UTC(1899, 11, 30);
export function getUtcDateFromSerial(serial: number): Date {
  const date = new Date(LEGACY_EPOCH_UTC_MS + Math.trunc(serial) * MILLISECONDS_PER_DAY);
  // Retain the old Date.UTC year handling as well as the epoch during this slice.
  return new Date(Date.UTC(date.getUTCFullYear(), date.getUTCMonth(), date.getUTCDate()));
}
export function buildLegacySerialFromUtcDate(date: Date): number {
  return (Date.UTC(date.getUTCFullYear(), date.getUTCMonth(), date.getUTCDate()) - LEGACY_EPOCH_UTC_MS) / MILLISECONDS_PER_DAY;
}

export function differenceInUtcDays(start: Date, end: Date): number {
  return Math.round((end.getTime() - start.getTime()) / MILLISECONDS_PER_DAY);
}

function isLeapYear(year: number): boolean {
  return (year % 4 === 0 && year % 100 !== 0) || year % 400 === 0;
}

function isLastDayOfFebruary(date: Date): boolean {
  if (date.getUTCMonth() !== 1) return false;
  const lastDay = new Date(Date.UTC(
    date.getUTCFullYear(),
    date.getUTCMonth() + 1,
    0,
  )).getUTCDate();
  return date.getUTCDate() === lastDay;
}

function hasLeapDayBetween(start: Date, end: Date): boolean {
  const startYear = start.getUTCFullYear();
  const startYearMarch = new Date(Date.UTC(startYear, 2, 1));
  if (
    isLeapYear(startYear)
    && start.getTime() < startYearMarch.getTime()
    && end.getTime() >= startYearMarch.getTime()
  ) {
    return true;
  }

  const endYear = end.getUTCFullYear();
  const endYearMarch = new Date(Date.UTC(endYear, 2, 1));
  return (
    isLeapYear(endYear)
    && end.getTime() >= endYearMarch.getTime()
    && start.getTime() < endYearMarch.getTime()
  );
}

function getActualActualYearFraction(start: Date, end: Date): number {
  const startYear = start.getUTCFullYear();
  const endYear = end.getUTCFullYear();
  const startMonth = start.getUTCMonth();
  const endMonth = end.getUTCMonth();
  const startDay = start.getUTCDate();
  const endDay = end.getUTCDate();
  const dayCount = differenceInUtcDays(start, end);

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
      || (endMonth === 1 && endDay === 29)
    ) {
      yearLength = 366;
    }
    return dayCount / yearLength;
  }

  const yearSpan = (endYear - startYear) + 1;
  const spanDays = differenceInUtcDays(
    new Date(Date.UTC(startYear, 0, 1)),
    new Date(Date.UTC(endYear + 1, 0, 1)),
  );
  return dayCount / (spanDays / yearSpan);
}

export function getUsThirty360DayCount(start: Date, end: Date): number {
  let startDay = start.getUTCDate();
  const startMonth = start.getUTCMonth() + 1;
  const startYear = start.getUTCFullYear();
  let endDay = end.getUTCDate();
  let endMonth = end.getUTCMonth() + 1;
  let endYear = end.getUTCFullYear();

  if (isLastDayOfFebruary(start)) {
    startDay = 30;
  }
  if (startDay === 31) {
    startDay = 30;
  }

  if (isLastDayOfFebruary(end) && isLastDayOfFebruary(start)) {
    endDay = 30;
  }

  if (endDay === 31) {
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

export function getEuropeanThirty360DayCount(start: Date, end: Date): number {
  const startDay = Math.min(start.getUTCDate(), 30);
  const endDay = Math.min(end.getUTCDate(), 30);
  const startMonth = start.getUTCMonth() + 1;
  const endMonth = end.getUTCMonth() + 1;
  const startYear = start.getUTCFullYear();
  const endYear = end.getUTCFullYear();
  return (
    ((endYear - startYear) * 360)
    + ((endMonth - startMonth) * 30)
    + (endDay - startDay)
  );
}

export function getYearFraction(start: Date, end: Date, basis: number): number {
  const dayCount = differenceInUtcDays(start, end);
  switch (basis) {
    case 0:
      return getUsThirty360DayCount(start, end) / 360;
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
