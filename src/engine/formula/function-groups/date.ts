import type { ASTNode } from "../ast";
import type { CellValue } from "../../core/types";
import type {
  FormulaFunctionDefinition,
  FormulaFunctionParameter,
} from "../function-definition";
import { SpreadsheetError, ErrorType, isError } from "../../core/errors";
import { coerceToNumeric, coerceToText } from "../coercion";
import {
  createVectorizedFunctionImplementation,
  type VectorizedFormulaFunctionArgument,
} from "../function-runner";
import { getCountArg } from "./shared";
import type { FormulaResult } from "../reference-value";
import {
  buildDateSerial,
  buildDateSerialFromDate,
  buildDateTimeSerialFromDate,
  buildTimeSerial,
  getSerialDateParts,
  parseTemporalInput,
} from "../../temporal";

const SECONDS_PER_DAY = 24 * 60 * 60;
const MILLISECONDS_PER_DAY = SECONDS_PER_DAY * 1000;
const UNIX_EPOCH_SERIAL = buildDateSerial(1970, 1, 1);
const DEFAULT_WEEKEND_DAYS = new Set<number>([0, 6]);

type DateEvalContext = Parameters<FormulaFunctionDefinition["impl"]>[1];
type WeekendDays = ReadonlySet<number>;

function getSerialNumberArg(
  value: FormulaResult,
  ctx: DateEvalContext,
): number | SpreadsheetError {
  const numeric = coerceToNumeric(value, ctx.numeric);
  if (isError(numeric)) return numeric;
  return ctx.numeric.toApproxNumber(numeric);
}

/**
 * Like getSerialNumberArg but additionally accepts text strings by parsing
 * them as date/time text via parseTemporalInput. Used by HOUR, MINUTE, SECOND.
 */
function getSerialNumberArgWithTextFallback(
  value: FormulaResult,
  ctx: DateEvalContext,
): number | SpreadsheetError {
  if (typeof value === "string") {
    const parsed = parseTemporalInput(
      value,
      ctx.locale,
      ctx.dateOrderPreference ?? "mdy",
      ctx.now,
    );
    if (parsed === null) return new SpreadsheetError(ErrorType.VALUE);
    return parsed.serialNumber;
  }
  return getSerialNumberArg(value, ctx);
}

/**
 * Like getWholeDateSerialArg but additionally accepts text strings by parsing
 * them as date text via parseTemporalInput. Used by DAYS and DATEDIF.
 */
function getWholeDateSerialArgWithTextFallback(
  value: FormulaResult,
  ctx: DateEvalContext,
): number | SpreadsheetError {
  if (typeof value === "string") {
    const parsed = parseTemporalInput(
      value,
      ctx.locale,
      ctx.dateOrderPreference ?? "mdy",
      ctx.now,
    );
    if (parsed === null || parsed.kind === "time") {
      return new SpreadsheetError(ErrorType.VALUE);
    }
    return Math.trunc(parsed.serialNumber);
  }
  return getWholeDateSerialArg(value, ctx);
}

// Cumulative days at the start of each month in Excel's 366-day 1900 calendar.
// EXCEL_1900_MONTH_START[i] = Excel doy of (month=i+1, day=1) - 1.
// Feb has 29 days here because Excel's 1900 includes the fake 1900-02-29.
const EXCEL_1900_MONTH_START = [0, 31, 60, 91, 121, 152, 182, 213, 244, 274, 305, 335];

/**
 * Build an Excel-compatible date serial from year/month/day components,
 * respecting the 1900 date system:
 * - Years 0..1899 are treated as offsets from 1900 (year += 1900).
 * - For year=1900 with a normal month (1..12), the Excel serial is computed
 *   directly as Excel-doy = month_start + day, so day-overflow forms like
 *   DATE(1900,1,60) and DATE(1900,3,0) correctly land on the fake 1900-02-29
 *   (serial 60), matching Excel's 366-day 1900 calendar.
 * - For year != 1900 (or month overflow that pushes out of 1900), fall back to
 *   JS Date arithmetic and apply a -1 offset for engine serials 2..60 (the
 *   engine's Jan 1..Feb 28 1900 range, which is one ahead of Excel's).
 */
function buildExcelDateSerial(year: number, month: number, day: number): number {
  const effectiveYear = year < 1900 ? year + 1900 : year;

  if (effectiveYear === 1900 && month >= 1 && month <= 12) {
    const excelDoy = EXCEL_1900_MONTH_START[month - 1] + day;
    if (excelDoy >= 1) return excelDoy;
    // doy < 1 (negative-day underflow): fall through to standard arithmetic.
  }

  const serial = buildDateSerial(effectiveYear, month, day);
  if (serial >= 2 && serial <= 60) {
    return serial - 1;
  }
  return serial;
}

function getWholeDateSerialArg(
  value: FormulaResult,
  ctx: DateEvalContext,
): number | SpreadsheetError {
  const serial = getSerialNumberArg(value, ctx);
  if (isError(serial)) return serial;
  return Math.trunc(serial);
}

function getUtcDateFromSerial(serial: number): Date {
  const { year, month, day } = getSerialDateParts(Math.trunc(serial));
  return new Date(Date.UTC(year, month - 1, day));
}

function getWholeDateArg(
  value: FormulaResult,
  ctx: DateEvalContext,
): Date | SpreadsheetError {
  const serial = getWholeDateSerialArg(value, ctx);
  if (isError(serial)) return serial;
  return getUtcDateFromSerial(serial);
}

function getWholeDateArgWithTextFallback(
  value: FormulaResult,
  ctx: DateEvalContext,
): Date | SpreadsheetError {
  const serial = getWholeDateSerialArgWithTextFallback(value, ctx);
  if (isError(serial)) return serial;
  return getUtcDateFromSerial(serial);
}

function buildSerialFromUtcDate(date: Date): number {
  return buildDateSerial(
    date.getUTCFullYear(),
    date.getUTCMonth() + 1,
    date.getUTCDate(),
  );
}

function addDaysToUtcDate(date: Date, days: number): Date {
  return new Date(date.getTime() + (days * MILLISECONDS_PER_DAY));
}

function addMonthsToUtcDate(date: Date, months: number): Date {
  const year = date.getUTCFullYear();
  const month = date.getUTCMonth();
  const day = date.getUTCDate();
  const maxDay = new Date(Date.UTC(year, month + months + 1, 0)).getUTCDate();
  return new Date(Date.UTC(year, month + months, Math.min(day, maxDay)));
}

function getEndOfMonthUtcDate(date: Date, monthsOffset: number): Date {
  return new Date(Date.UTC(
    date.getUTCFullYear(),
    date.getUTCMonth() + monthsOffset + 1,
    0,
  ));
}

function differenceInUtcDays(start: Date, end: Date): number {
  return Math.round((end.getTime() - start.getTime()) / MILLISECONDS_PER_DAY);
}

function getWholeMonthsBetween(start: Date, end: Date): number {
  let months = (
    ((end.getUTCFullYear() - start.getUTCFullYear()) * 12)
    + (end.getUTCMonth() - start.getUTCMonth())
  );
  if (addMonthsToUtcDate(start, months).getTime() > end.getTime()) {
    months -= 1;
  }
  return months;
}

function startOfUtcWeek(date: Date, weekStart: number): Date {
  const delta = (date.getUTCDay() - weekStart + 7) % 7;
  return addDaysToUtcDate(date, -delta);
}

function getWeekStartDay(returnType: number): number | SpreadsheetError {
  switch (returnType) {
    case 1:
    case 17:
      return 0;
    case 2:
    case 11:
      return 1;
    case 12:
      return 2;
    case 13:
      return 3;
    case 14:
      return 4;
    case 15:
      return 5;
    case 16:
      return 6;
    case 21:
      return 1;
    default:
      return new SpreadsheetError(ErrorType.NUM);
  }
}

function getIsoWeekNumber(date: Date): number {
  const target = new Date(date.getTime());
  const weekday = target.getUTCDay() || 7;
  target.setUTCDate(target.getUTCDate() + 4 - weekday);
  const yearStart = new Date(Date.UTC(target.getUTCFullYear(), 0, 1));
  return Math.floor(differenceInUtcDays(yearStart, target) / 7) + 1;
}

function getWeekNumber(
  serial: number,
  returnType: number,
): number | SpreadsheetError {
  const date = getUtcDateFromSerial(serial);
  if (returnType === 21) {
    return getIsoWeekNumber(date);
  }

  const weekStart = getWeekStartDay(returnType);
  if (isError(weekStart)) return weekStart;

  const yearStart = new Date(Date.UTC(date.getUTCFullYear(), 0, 1));
  const firstWeekStart = startOfUtcWeek(yearStart, weekStart);
  return Math.floor(differenceInUtcDays(firstWeekStart, date) / 7) + 1;
}

function getDateUnitArg(
  value: FormulaResult,
  ctx: DateEvalContext,
): string | SpreadsheetError {
  if (isError(value)) return value;
  return coerceToText(value, ctx.numeric).trim().toUpperCase();
}

function getDateDifference(
  start: Date,
  end: Date,
  unit: string,
): number | SpreadsheetError {
  if (start.getTime() > end.getTime()) {
    return new SpreadsheetError(ErrorType.NUM);
  }

  const wholeMonths = getWholeMonthsBetween(start, end);
  switch (unit) {
    case "D":
      return differenceInUtcDays(start, end);
    case "M":
      return wholeMonths;
    case "Y":
      return Math.floor(wholeMonths / 12);
    case "MD":
      return differenceInUtcDays(addMonthsToUtcDate(start, wholeMonths), end);
    case "YM":
      return wholeMonths % 12;
    case "YD":
      return differenceInUtcDays(
        addMonthsToUtcDate(start, Math.floor(wholeMonths / 12) * 12),
        end,
      );
    default:
      return new SpreadsheetError(ErrorType.VALUE);
  }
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

function buildWeekendDaysFromNumber(code: number): WeekendDays | SpreadsheetError {
  if (code >= 1 && code <= 7) {
    const pairedWeekendStartDays = [6, 0, 1, 2, 3, 4, 5] as const;
    const startDay = pairedWeekendStartDays[code - 1];
    return new Set([startDay, (startDay + 1) % 7]);
  }

  if (code >= 11 && code <= 17) {
    return new Set([code - 11]);
  }

  return new SpreadsheetError(ErrorType.NUM);
}

function buildWeekendDaysFromMask(mask: string): WeekendDays | SpreadsheetError {
  // Per MS docs: a mask of "1111111" is valid and means every day is a weekend,
  // resulting in 0 business days for any date range.
  if (mask.length !== 7 || /[^01]/.test(mask)) {
    return new SpreadsheetError(ErrorType.VALUE);
  }

  const weekendDays = new Set<number>();
  for (let i = 0; i < mask.length; i += 1) {
    if (mask[i] === "1") {
      // Weekend masks start on Monday, while JS dates start on Sunday.
      weekendDays.add((i + 1) % 7);
    }
  }
  return weekendDays;
}

function getWeekendDaysArg(
  value: FormulaResult,
  ctx: DateEvalContext,
): WeekendDays | SpreadsheetError {
  if (isError(value)) return value;
  if (typeof value === "string") {
    const trimmed = value.trim();
    if (trimmed.length === 7) {
      return buildWeekendDaysFromMask(trimmed);
    }
  }

  const code = getCountArg(value, ctx);
  if (isError(code)) return code;
  return buildWeekendDaysFromNumber(code);
}

function isWeekendUtcDate(
  date: Date,
  weekendDays: WeekendDays = DEFAULT_WEEKEND_DAYS,
): boolean {
  return weekendDays.has(date.getUTCDay());
}

function isBusinessDay(
  date: Date,
  holidaySerials: ReadonlySet<number>,
  weekendDays: WeekendDays = DEFAULT_WEEKEND_DAYS,
): boolean {
  return !isWeekendUtcDate(date, weekendDays) && !holidaySerials.has(buildSerialFromUtcDate(date));
}

function collectHolidaySerials(
  arg: ASTNode | undefined,
  ctx: DateEvalContext,
  evaluate: (node: ASTNode, ctx: DateEvalContext) => FormulaResult,
): Set<number> | SpreadsheetError {
  const serials = new Set<number>();
  if (!arg) return serials;

  if (arg.type === "range") {
    const sheet = arg.start.sheet ?? ctx.currentSheet;
    const startRow = Math.min(arg.start.row, arg.end.row);
    const endRow = Math.max(arg.start.row, arg.end.row);
    const startCol = Math.min(arg.start.col, arg.end.col);
    const endCol = Math.max(arg.start.col, arg.end.col);
    const values = ctx.getRangeValues(sheet, startRow, startCol, endRow, endCol);
    for (const row of values) {
      for (const value of row) {
        if (value === null || value === "") continue;
        const serial = getWholeDateSerialArg(value, ctx);
        if (isError(serial)) return serial;
        serials.add(serial);
      }
    }
    return serials;
  }

  const value = evaluate(arg, ctx);
  if (value === null || value === "") return serials;
  const serial = getWholeDateSerialArg(value, ctx);
  if (isError(serial)) return serial;
  serials.add(serial);
  return serials;
}

function shiftBusinessDays(
  start: Date,
  days: number,
  holidaySerials: ReadonlySet<number>,
  weekendDays: WeekendDays = DEFAULT_WEEKEND_DAYS,
): Date | SpreadsheetError {
  if (days === 0) return start;

  let current = start;
  let remaining = Math.abs(days);
  const direction = days < 0 ? -1 : 1;

  while (remaining > 0) {
    current = addDaysToUtcDate(current, direction);
    if (!Number.isFinite(current.getTime())) {
      return new SpreadsheetError(ErrorType.NUM);
    }
    if (isBusinessDay(current, holidaySerials, weekendDays)) {
      remaining -= 1;
    }
  }

  return current;
}

function countBusinessDaysBetween(
  start: Date,
  end: Date,
  holidaySerials: ReadonlySet<number>,
  weekendDays: WeekendDays = DEFAULT_WEEKEND_DAYS,
): number {
  let count = 0;
  for (let current = start; current.getTime() <= end.getTime(); current = addDaysToUtcDate(current, 1)) {
    if (isBusinessDay(current, holidaySerials, weekendDays)) {
      count += 1;
    }
  }
  return count;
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

function getUsThirty360DayCount(start: Date, end: Date): number {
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

function getEuropeanThirty360DayCount(start: Date, end: Date): number {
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

function getYearFraction(start: Date, end: Date, basis: number): number {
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

function getEpochToDateSerial(
  timestamp: number,
  unit: number,
): number | SpreadsheetError {
  if (timestamp < 0 || !Number.isFinite(timestamp)) {
    return new SpreadsheetError(ErrorType.NUM);
  }

  let milliseconds: number;
  switch (unit) {
    case 1:
      milliseconds = Math.trunc(timestamp * 1000);
      break;
    case 2:
      milliseconds = Math.trunc(timestamp);
      break;
    case 3:
      milliseconds = Math.trunc(timestamp / 1000);
      break;
    default:
      return new SpreadsheetError(ErrorType.NUM);
  }

  if (!Number.isFinite(milliseconds)) {
    return new SpreadsheetError(ErrorType.NUM);
  }

  return UNIX_EPOCH_SERIAL + (milliseconds / MILLISECONDS_PER_DAY);
}

function getWeekdayNumber(serial: number, returnType: number): number | SpreadsheetError {
  const { year, month, day } = getSerialDateParts(serial);
  const weekday = new Date(Date.UTC(year, month - 1, day)).getUTCDay();

  switch (returnType) {
    case 1:
      return weekday + 1;
    case 2:
    case 11:
      return weekday === 0 ? 7 : weekday;
    case 3:
      return weekday === 0 ? 6 : weekday - 1;
    case 12:
      return ((weekday + 5) % 7) + 1;
    case 13:
      return ((weekday + 4) % 7) + 1;
    case 14:
      return ((weekday + 3) % 7) + 1;
    case 15:
      return ((weekday + 2) % 7) + 1;
    case 16:
      return ((weekday + 1) % 7) + 1;
    case 17:
      return weekday + 1;
    default:
      return new SpreadsheetError(ErrorType.NUM);
  }
}

function getEvaluationNow(ctx: DateEvalContext): Date {
  return ctx.now ?? new Date();
}

type DateFunctionBase = Omit<FormulaFunctionDefinition, "impl" | "parameters">;

function defineVectorizedDateFunction(
  definition: DateFunctionBase & {
    parameters?: readonly FormulaFunctionParameter[];
  },
  implementation: (
    args: readonly VectorizedFormulaFunctionArgument[],
    ctx: DateEvalContext,
  ) => CellValue,
): FormulaFunctionDefinition {
  const { parameters = [], ...baseDefinition } = definition;
  return {
    ...baseDefinition,
    parameters,
    impl: createVectorizedFunctionImplementation({
      parameters,
      implementation: (args, ctx) => implementation(args, ctx as DateEvalContext),
    }),
  };
}

function getRequiredParameterCount(
  parameters: readonly FormulaFunctionParameter[],
): number {
  return parameters.filter(
    (parameter) => !parameter.optional && parameter.defaultValue === undefined,
  ).length;
}

function defineHolidayAwareDateFunction(
  definition: DateFunctionBase & {
    parameters: readonly FormulaFunctionParameter[];
    holidayArgIndex: number;
  },
  implementation: (
    args: readonly VectorizedFormulaFunctionArgument[],
    ctx: DateEvalContext,
    holidaySerials: ReadonlySet<number>,
  ) => CellValue,
): FormulaFunctionDefinition {
  const { holidayArgIndex, parameters, ...baseDefinition } = definition;
  const requiredCount = getRequiredParameterCount(parameters);
  const maxCount = holidayArgIndex + 1;

  return {
    ...baseDefinition,
    parameters,
    impl: (args, ctx, evaluate) => {
      if (args.length < requiredCount || args.length > maxCount) {
        return new SpreadsheetError(ErrorType.VALUE);
      }

      const holidaySerials = collectHolidaySerials(args[holidayArgIndex], ctx, evaluate);
      if (isError(holidaySerials)) return holidaySerials;

      const vectorizedImpl = createVectorizedFunctionImplementation({
        parameters,
        implementation: (vectorizedArgs, innerCtx) => implementation(
          vectorizedArgs,
          innerCtx as DateEvalContext,
          holidaySerials,
        ),
      });

      return vectorizedImpl(
        args.slice(0, Math.min(args.length, holidayArgIndex)),
        ctx,
        evaluate,
      );
    },
  };
}

export const DATE_FUNCTIONS: FormulaFunctionDefinition[] = [
  defineVectorizedDateFunction(
    {
      id: "date",
      canonicalName: "DATE",
      category: "date",
      localizedNames: {
        en: ["DATE"],
        fr: ["DATE"],
      },
      parameters: [{ kind: "count" }, { kind: "count" }, { kind: "count" }],
    },
    ([year, month, day], ctx) => {
      const dateYear = year as number;
      if (dateYear < 0) return new SpreadsheetError(ErrorType.NUM);
      return ctx.numeric.fromNumber(
        buildExcelDateSerial(dateYear, month as number, day as number),
      );
    },
  ),
  defineVectorizedDateFunction(
    {
      id: "time",
      canonicalName: "TIME",
      category: "date",
      localizedNames: {
        en: ["TIME"],
        fr: ["TEMPS"],
      },
      parameters: [{ kind: "count" }, { kind: "count" }, { kind: "count" }],
    },
    ([hours, minutes, seconds], ctx) => {
      const timeHours = hours as number;
      const timeMinutes = minutes as number;
      const timeSeconds = seconds as number;
      if (timeHours > 32767 || timeMinutes > 32767 || timeSeconds > 32767) {
        return new SpreadsheetError(ErrorType.NUM);
      }
      if (timeHours < 0 || timeMinutes < 0 || timeSeconds < 0) {
        return new SpreadsheetError(ErrorType.VALUE);
      }
      const totalSeconds = (timeHours * 3600) + (timeMinutes * 60) + timeSeconds;
      const normalizedSeconds = totalSeconds % SECONDS_PER_DAY;
      const normalizedHours = Math.floor(normalizedSeconds / 3600);
      const normalizedMinutes = Math.floor((normalizedSeconds % 3600) / 60);
      const normalizedRemainderSeconds = normalizedSeconds % 60;
      return ctx.numeric.fromNumber(
        buildTimeSerial(normalizedHours, normalizedMinutes, normalizedRemainderSeconds),
      );
    },
  ),
  defineVectorizedDateFunction(
    {
      id: "today",
      canonicalName: "TODAY",
      category: "date",
      volatile: true,
      localizedNames: {
        en: ["TODAY"],
        fr: ["AUJOURDHUI"],
      },
    },
    (_args, ctx) => ctx.numeric.fromNumber(buildDateSerialFromDate(getEvaluationNow(ctx))),
  ),
  defineVectorizedDateFunction(
    {
      id: "now",
      canonicalName: "NOW",
      category: "date",
      volatile: true,
      localizedNames: {
        en: ["NOW"],
        fr: ["MAINTENANT"],
      },
    },
    (_args, ctx) => ctx.numeric.fromNumber(buildDateTimeSerialFromDate(getEvaluationNow(ctx))),
  ),
  defineVectorizedDateFunction(
    {
      id: "year",
      canonicalName: "YEAR",
      category: "date",
      localizedNames: {
        en: ["YEAR"],
        fr: ["ANNEE"],
      },
      parameters: [{ kind: "approx-number" }],
    },
    ([serial], ctx) => ctx.numeric.fromNumber(getSerialDateParts(serial as number).year),
  ),
  defineVectorizedDateFunction(
    {
      id: "month",
      canonicalName: "MONTH",
      category: "date",
      localizedNames: {
        en: ["MONTH"],
        fr: ["MOIS"],
      },
      parameters: [{ kind: "approx-number" }],
    },
    ([serial], ctx) => ctx.numeric.fromNumber(getSerialDateParts(serial as number).month),
  ),
  defineVectorizedDateFunction(
    {
      id: "day",
      canonicalName: "DAY",
      category: "date",
      localizedNames: {
        en: ["DAY"],
        fr: ["JOUR"],
      },
      parameters: [{ kind: "approx-number" }],
    },
    ([serial], ctx) => ctx.numeric.fromNumber(getSerialDateParts(serial as number).day),
  ),
  defineVectorizedDateFunction(
    {
      id: "hour",
      canonicalName: "HOUR",
      category: "date",
      localizedNames: {
        en: ["HOUR"],
        fr: ["HEURE"],
      },
      parameters: [{}],
    },
    ([value], ctx) => {
      const serial = getSerialNumberArgWithTextFallback(value as CellValue, ctx);
      if (isError(serial)) return serial;
      return ctx.numeric.fromNumber(getSerialDateParts(serial).hours24);
    },
  ),
  defineVectorizedDateFunction(
    {
      id: "minute",
      canonicalName: "MINUTE",
      category: "date",
      localizedNames: {
        en: ["MINUTE"],
        fr: ["MINUTE"],
      },
      parameters: [{}],
    },
    ([value], ctx) => {
      const serial = getSerialNumberArgWithTextFallback(value as CellValue, ctx);
      if (isError(serial)) return serial;
      return ctx.numeric.fromNumber(getSerialDateParts(serial).minutes);
    },
  ),
  defineVectorizedDateFunction(
    {
      id: "second",
      canonicalName: "SECOND",
      category: "date",
      localizedNames: {
        en: ["SECOND"],
        fr: ["SECONDE"],
      },
      parameters: [{}],
    },
    ([value], ctx) => {
      const serial = getSerialNumberArgWithTextFallback(value as CellValue, ctx);
      if (isError(serial)) return serial;
      return ctx.numeric.fromNumber(getSerialDateParts(serial).seconds);
    },
  ),
  defineVectorizedDateFunction(
    {
      id: "weekday",
      canonicalName: "WEEKDAY",
      category: "date",
      localizedNames: {
        en: ["WEEKDAY"],
        fr: ["JOURSEM"],
      },
      parameters: [
        { kind: "approx-number" },
        { kind: "count", optional: true, defaultValue: 1 },
      ],
    },
    ([serial, returnType], ctx) => {
      const weekday = getWeekdayNumber(serial as number, returnType as number);
      if (isError(weekday)) return weekday;
      return ctx.numeric.fromNumber(weekday);
    },
  ),
  defineVectorizedDateFunction(
    {
      id: "days",
      canonicalName: "DAYS",
      category: "date",
      localizedNames: {
        en: ["DAYS"],
        fr: ["JOURS"],
      },
      parameters: [{}, {}],
    },
    ([endValue, startValue], ctx) => {
      const endSerial = getWholeDateSerialArgWithTextFallback(endValue as CellValue, ctx);
      if (isError(endSerial)) return endSerial;
      const startSerial = getWholeDateSerialArgWithTextFallback(startValue as CellValue, ctx);
      if (isError(startSerial)) return startSerial;
      return ctx.numeric.fromNumber(endSerial - startSerial);
    },
  ),
  defineVectorizedDateFunction(
    {
      id: "days360",
      canonicalName: "DAYS360",
      category: "date",
      localizedNames: {
        en: ["DAYS360"],
        fr: ["JOURS360"],
      },
      parameters: [{}, {}, { kind: "count", optional: true, defaultValue: 0 }],
    },
    ([startValue, endValue, method], ctx) => {
      const startDate = getWholeDateArg(startValue as CellValue, ctx);
      if (isError(startDate)) return startDate;
      const endDate = getWholeDateArg(endValue as CellValue, ctx);
      if (isError(endDate)) return endDate;
      return ctx.numeric.fromNumber(
        (method as number) === 0
          ? getUsThirty360DayCount(startDate, endDate)
          : getEuropeanThirty360DayCount(startDate, endDate),
      );
    },
  ),
  defineVectorizedDateFunction(
    {
      id: "datedif",
      canonicalName: "DATEDIF",
      category: "date",
      localizedNames: {
        en: ["DATEDIF"],
        fr: ["DATEDIF"],
      },
      parameters: [{}, {}, {}],
    },
    ([startValue, endValue, unitValue], ctx) => {
      const startDate = getWholeDateArgWithTextFallback(startValue as CellValue, ctx);
      if (isError(startDate)) return startDate;
      const endDate = getWholeDateArgWithTextFallback(endValue as CellValue, ctx);
      if (isError(endDate)) return endDate;
      const unit = getDateUnitArg(unitValue as CellValue, ctx);
      if (isError(unit)) return unit;
      const diff = getDateDifference(startDate, endDate, unit);
      if (isError(diff)) return diff;
      return ctx.numeric.fromNumber(diff);
    },
  ),
  defineVectorizedDateFunction(
    {
      id: "edate",
      canonicalName: "EDATE",
      category: "date",
      localizedNames: {
        en: ["EDATE"],
        fr: ["MOIS.DECALER"],
      },
      parameters: [{}, { kind: "count" }],
    },
    ([startValue, months], ctx) => {
      const startDate = getWholeDateArg(startValue as CellValue, ctx);
      if (isError(startDate)) return startDate;
      return ctx.numeric.fromNumber(
        buildSerialFromUtcDate(addMonthsToUtcDate(startDate, months as number)),
      );
    },
  ),
  defineVectorizedDateFunction(
    {
      id: "eomonth",
      canonicalName: "EOMONTH",
      category: "date",
      localizedNames: {
        en: ["EOMONTH"],
        fr: ["FIN.MOIS"],
      },
      parameters: [{}, { kind: "count" }],
    },
    ([startValue, months], ctx) => {
      const startDate = getWholeDateArg(startValue as CellValue, ctx);
      if (isError(startDate)) return startDate;
      return ctx.numeric.fromNumber(
        buildSerialFromUtcDate(getEndOfMonthUtcDate(startDate, months as number)),
      );
    },
  ),
  defineHolidayAwareDateFunction(
    {
      id: "workday",
      canonicalName: "WORKDAY",
      category: "date",
      localizedNames: {
        en: ["WORKDAY"],
        fr: ["SERIE.JOUR.OUVRE"],
      },
      parameters: [{}, { kind: "count" }],
      holidayArgIndex: 2,
    },
    ([startValue, days], ctx, holidaySerials) => {
      const startDate = getWholeDateArg(startValue as CellValue, ctx);
      if (isError(startDate)) return startDate;
      const resultDate = shiftBusinessDays(startDate, days as number, holidaySerials);
      if (isError(resultDate)) return resultDate;
      return ctx.numeric.fromNumber(buildSerialFromUtcDate(resultDate));
    },
  ),
  defineHolidayAwareDateFunction(
    {
      id: "workday_intl",
      canonicalName: "WORKDAY.INTL",
      category: "date",
      localizedNames: {
        en: ["WORKDAY.INTL"],
        fr: ["SERIE.JOUR.OUVRE.INTL"],
      },
      parameters: [
        {},
        { kind: "count" },
        { optional: true, defaultValue: 1 },
      ],
      holidayArgIndex: 3,
    },
    ([startValue, days, weekendValue], ctx, holidaySerials) => {
      const startDate = getWholeDateArg(startValue as CellValue, ctx);
      if (isError(startDate)) return startDate;
      const weekendDays = getWeekendDaysArg(weekendValue as CellValue, ctx);
      if (isError(weekendDays)) return weekendDays;
      const resultDate = shiftBusinessDays(
        startDate,
        days as number,
        holidaySerials,
        weekendDays,
      );
      if (isError(resultDate)) return resultDate;
      return ctx.numeric.fromNumber(buildSerialFromUtcDate(resultDate));
    },
  ),
  defineHolidayAwareDateFunction(
    {
      id: "networkdays",
      canonicalName: "NETWORKDAYS",
      category: "date",
      localizedNames: {
        en: ["NETWORKDAYS"],
        fr: ["NB.JOURS.OUVRES"],
      },
      parameters: [{}, {}],
      holidayArgIndex: 2,
    },
    ([startValue, endValue], ctx, holidaySerials) => {
      const startDate = getWholeDateArg(startValue as CellValue, ctx);
      if (isError(startDate)) return startDate;
      const endDate = getWholeDateArg(endValue as CellValue, ctx);
      if (isError(endDate)) return endDate;

      const startTime = startDate.getTime();
      const endTime = endDate.getTime();
      const sign = startTime <= endTime ? 1 : -1;
      const rangeStart = sign === 1 ? startDate : endDate;
      const rangeEnd = sign === 1 ? endDate : startDate;

      return ctx.numeric.fromNumber(
        sign * countBusinessDaysBetween(rangeStart, rangeEnd, holidaySerials),
      );
    },
  ),
  defineHolidayAwareDateFunction(
    {
      id: "networkdays_intl",
      canonicalName: "NETWORKDAYS.INTL",
      category: "date",
      localizedNames: {
        en: ["NETWORKDAYS.INTL"],
        fr: ["NB.JOURS.OUVRES.INTL"],
      },
      parameters: [
        {},
        {},
        { optional: true, defaultValue: 1 },
      ],
      holidayArgIndex: 3,
    },
    ([startValue, endValue, weekendValue], ctx, holidaySerials) => {
      const startDate = getWholeDateArg(startValue as CellValue, ctx);
      if (isError(startDate)) return startDate;
      const endDate = getWholeDateArg(endValue as CellValue, ctx);
      if (isError(endDate)) return endDate;
      const weekendDays = getWeekendDaysArg(weekendValue as CellValue, ctx);
      if (isError(weekendDays)) return weekendDays;

      const startTime = startDate.getTime();
      const endTime = endDate.getTime();
      const sign = startTime <= endTime ? 1 : -1;
      const rangeStart = sign === 1 ? startDate : endDate;
      const rangeEnd = sign === 1 ? endDate : startDate;

      return ctx.numeric.fromNumber(
        sign * countBusinessDaysBetween(rangeStart, rangeEnd, holidaySerials, weekendDays),
      );
    },
  ),
  defineVectorizedDateFunction(
    {
      id: "epochtodate",
      canonicalName: "EPOCHTODATE",
      category: "date",
      localizedNames: {
        en: ["EPOCHTODATE"],
        fr: ["EPOCHTODATE"],
      },
      parameters: [
        { kind: "approx-number" },
        { kind: "count", optional: true, defaultValue: 1 },
      ],
    },
    ([timestamp, unit], ctx) => {
      const serial = getEpochToDateSerial(timestamp as number, unit as number);
      if (isError(serial)) return serial;
      return ctx.numeric.fromNumber(serial);
    },
  ),
  defineVectorizedDateFunction(
    {
      id: "yearfrac",
      canonicalName: "YEARFRAC",
      category: "date",
      localizedNames: {
        en: ["YEARFRAC"],
        fr: ["FRACTION.ANNEE"],
      },
      parameters: [{}, {}, { kind: "count", optional: true, defaultValue: 0 }],
    },
    ([startValue, endValue, basis], ctx) => {
      const startSerial = getWholeDateSerialArg(startValue as CellValue, ctx);
      if (isError(startSerial)) return startSerial;
      const endSerial = getWholeDateSerialArg(endValue as CellValue, ctx);
      if (isError(endSerial)) return endSerial;
      const yearBasis = basis as number;
      if (yearBasis < 0 || yearBasis > 4) {
        return new SpreadsheetError(ErrorType.NUM);
      }

      const sign = startSerial <= endSerial ? 1 : -1;
      const normalizedStart = sign === 1
        ? getUtcDateFromSerial(startSerial)
        : getUtcDateFromSerial(endSerial);
      const normalizedEnd = sign === 1
        ? getUtcDateFromSerial(endSerial)
        : getUtcDateFromSerial(startSerial);

      return ctx.numeric.fromNumber(
        sign * getYearFraction(normalizedStart, normalizedEnd, yearBasis),
      );
    },
  ),
  defineVectorizedDateFunction(
    {
      id: "weeknum",
      canonicalName: "WEEKNUM",
      category: "date",
      localizedNames: {
        en: ["WEEKNUM"],
        fr: ["NO.SEMAINE"],
      },
      parameters: [
        { kind: "count" },
        { kind: "count", optional: true, defaultValue: 1 },
      ],
    },
    ([serial, returnType], ctx) => {
      const weekNumber = getWeekNumber(serial as number, returnType as number);
      if (isError(weekNumber)) return weekNumber;
      return ctx.numeric.fromNumber(weekNumber);
    },
  ),
  defineVectorizedDateFunction(
    {
      id: "isoweeknum",
      canonicalName: "ISOWEEKNUM",
      category: "date",
      localizedNames: {
        en: ["ISOWEEKNUM"],
        fr: ["NO.SEMAINE.ISO"],
      },
      parameters: [{ kind: "count" }],
    },
    ([serial], ctx) => ctx.numeric.fromNumber(getIsoWeekNumber(getUtcDateFromSerial(serial as number))),
  ),
];
