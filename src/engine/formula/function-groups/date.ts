import type { CellValue } from "../../core/types";
import type { FormulaFunctionDefinition } from "../function-definition";
import { SpreadsheetError, ErrorType, isError } from "../../core/errors";
import { coerceToNumeric, coerceToText } from "../coercion";
import { getCountArg } from "./shared";
import {
  buildDateSerial,
  buildDateSerialFromDate,
  buildDateTimeSerialFromDate,
  buildTimeSerial,
  getSerialDateParts,
} from "../../temporal";

const SECONDS_PER_DAY = 24 * 60 * 60;
const MILLISECONDS_PER_DAY = SECONDS_PER_DAY * 1000;

type DateEvalContext = Parameters<FormulaFunctionDefinition["impl"]>[1];

function getSerialNumberArg(
  value: CellValue,
  ctx: DateEvalContext,
): number | SpreadsheetError {
  const numeric = coerceToNumeric(value, ctx.numeric);
  if (isError(numeric)) return numeric;
  return ctx.numeric.toApproxNumber(numeric);
}

function getWholeDateSerialArg(
  value: CellValue,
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
  value: CellValue,
  ctx: DateEvalContext,
): Date | SpreadsheetError {
  const serial = getWholeDateSerialArg(value, ctx);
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
  value: CellValue,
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
      return new SpreadsheetError(ErrorType.VALUE);
  }
}

function getEvaluationNow(ctx: DateEvalContext): Date {
  return ctx.now ?? new Date();
}

export const DATE_FUNCTIONS: FormulaFunctionDefinition[] = [
  {
    id: "date",
    canonicalName: "DATE",
    category: "date",
    localizedNames: {
      en: ["DATE"],
      fr: ["DATE"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 3) return new SpreadsheetError(ErrorType.VALUE);
      const year = getCountArg(evaluate(args[0], ctx), ctx);
      if (isError(year)) return year;
      const month = getCountArg(evaluate(args[1], ctx), ctx);
      if (isError(month)) return month;
      const day = getCountArg(evaluate(args[2], ctx), ctx);
      if (isError(day)) return day;
      if (year < 0) return new SpreadsheetError(ErrorType.VALUE);
      return ctx.numeric.fromNumber(buildDateSerial(year, month, day));
    },
  },
  {
    id: "time",
    canonicalName: "TIME",
    category: "date",
    localizedNames: {
      en: ["TIME"],
      fr: ["TEMPS"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 3) return new SpreadsheetError(ErrorType.VALUE);
      const hours = getCountArg(evaluate(args[0], ctx), ctx);
      if (isError(hours)) return hours;
      const minutes = getCountArg(evaluate(args[1], ctx), ctx);
      if (isError(minutes)) return minutes;
      const seconds = getCountArg(evaluate(args[2], ctx), ctx);
      if (isError(seconds)) return seconds;
      if (hours < 0 || minutes < 0 || seconds < 0) {
        return new SpreadsheetError(ErrorType.VALUE);
      }
      const totalSeconds = (hours * 3600) + (minutes * 60) + seconds;
      const normalizedSeconds = totalSeconds % SECONDS_PER_DAY;
      const normalizedHours = Math.floor(normalizedSeconds / 3600);
      const normalizedMinutes = Math.floor((normalizedSeconds % 3600) / 60);
      const normalizedRemainderSeconds = normalizedSeconds % 60;
      return ctx.numeric.fromNumber(
        buildTimeSerial(normalizedHours, normalizedMinutes, normalizedRemainderSeconds),
      );
    },
  },
  {
    id: "today",
    canonicalName: "TODAY",
    category: "date",
    volatile: true,
    localizedNames: {
      en: ["TODAY"],
      fr: ["AUJOURDHUI"],
    },
    impl: (args, ctx) => {
      if (args.length !== 0) return new SpreadsheetError(ErrorType.VALUE);
      return ctx.numeric.fromNumber(buildDateSerialFromDate(getEvaluationNow(ctx)));
    },
  },
  {
    id: "now",
    canonicalName: "NOW",
    category: "date",
    volatile: true,
    localizedNames: {
      en: ["NOW"],
      fr: ["MAINTENANT"],
    },
    impl: (args, ctx) => {
      if (args.length !== 0) return new SpreadsheetError(ErrorType.VALUE);
      return ctx.numeric.fromNumber(buildDateTimeSerialFromDate(getEvaluationNow(ctx)));
    },
  },
  {
    id: "year",
    canonicalName: "YEAR",
    category: "date",
    localizedNames: {
      en: ["YEAR"],
      fr: ["ANNEE"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
      const serial = getSerialNumberArg(evaluate(args[0], ctx), ctx);
      if (isError(serial)) return serial;
      return ctx.numeric.fromNumber(getSerialDateParts(serial).year);
    },
  },
  {
    id: "month",
    canonicalName: "MONTH",
    category: "date",
    localizedNames: {
      en: ["MONTH"],
      fr: ["MOIS"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
      const serial = getSerialNumberArg(evaluate(args[0], ctx), ctx);
      if (isError(serial)) return serial;
      return ctx.numeric.fromNumber(getSerialDateParts(serial).month);
    },
  },
  {
    id: "day",
    canonicalName: "DAY",
    category: "date",
    localizedNames: {
      en: ["DAY"],
      fr: ["JOUR"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
      const serial = getSerialNumberArg(evaluate(args[0], ctx), ctx);
      if (isError(serial)) return serial;
      return ctx.numeric.fromNumber(getSerialDateParts(serial).day);
    },
  },
  {
    id: "hour",
    canonicalName: "HOUR",
    category: "date",
    localizedNames: {
      en: ["HOUR"],
      fr: ["HEURE"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
      const serial = getSerialNumberArg(evaluate(args[0], ctx), ctx);
      if (isError(serial)) return serial;
      return ctx.numeric.fromNumber(getSerialDateParts(serial).hours24);
    },
  },
  {
    id: "minute",
    canonicalName: "MINUTE",
    category: "date",
    localizedNames: {
      en: ["MINUTE"],
      fr: ["MINUTE"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
      const serial = getSerialNumberArg(evaluate(args[0], ctx), ctx);
      if (isError(serial)) return serial;
      return ctx.numeric.fromNumber(getSerialDateParts(serial).minutes);
    },
  },
  {
    id: "second",
    canonicalName: "SECOND",
    category: "date",
    localizedNames: {
      en: ["SECOND"],
      fr: ["SECONDE"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
      const serial = getSerialNumberArg(evaluate(args[0], ctx), ctx);
      if (isError(serial)) return serial;
      return ctx.numeric.fromNumber(getSerialDateParts(serial).seconds);
    },
  },
  {
    id: "weekday",
    canonicalName: "WEEKDAY",
    category: "date",
    localizedNames: {
      en: ["WEEKDAY"],
      fr: ["JOURSEM"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length < 1 || args.length > 2) return new SpreadsheetError(ErrorType.VALUE);
      const serial = getSerialNumberArg(evaluate(args[0], ctx), ctx);
      if (isError(serial)) return serial;
      const returnType = args.length === 2
        ? getCountArg(evaluate(args[1], ctx), ctx)
        : 1;
      if (isError(returnType)) return returnType;
      const weekday = getWeekdayNumber(serial, returnType);
      if (isError(weekday)) return weekday;
      return ctx.numeric.fromNumber(weekday);
    },
  },
  {
    id: "days",
    canonicalName: "DAYS",
    category: "date",
    localizedNames: {
      en: ["DAYS"],
      fr: ["JOURS"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 2) return new SpreadsheetError(ErrorType.VALUE);
      const endSerial = getWholeDateSerialArg(evaluate(args[0], ctx), ctx);
      if (isError(endSerial)) return endSerial;
      const startSerial = getWholeDateSerialArg(evaluate(args[1], ctx), ctx);
      if (isError(startSerial)) return startSerial;
      return ctx.numeric.fromNumber(endSerial - startSerial);
    },
  },
  {
    id: "datedif",
    canonicalName: "DATEDIF",
    category: "date",
    localizedNames: {
      en: ["DATEDIF"],
      fr: ["DATEDIF"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 3) return new SpreadsheetError(ErrorType.VALUE);
      const startDate = getWholeDateArg(evaluate(args[0], ctx), ctx);
      if (isError(startDate)) return startDate;
      const endDate = getWholeDateArg(evaluate(args[1], ctx), ctx);
      if (isError(endDate)) return endDate;
      const unit = getDateUnitArg(evaluate(args[2], ctx), ctx);
      if (isError(unit)) return unit;
      const diff = getDateDifference(startDate, endDate, unit);
      if (isError(diff)) return diff;
      return ctx.numeric.fromNumber(diff);
    },
  },
  {
    id: "edate",
    canonicalName: "EDATE",
    category: "date",
    localizedNames: {
      en: ["EDATE"],
      fr: ["MOIS.DECALER"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 2) return new SpreadsheetError(ErrorType.VALUE);
      const startDate = getWholeDateArg(evaluate(args[0], ctx), ctx);
      if (isError(startDate)) return startDate;
      const months = getCountArg(evaluate(args[1], ctx), ctx);
      if (isError(months)) return months;
      return ctx.numeric.fromNumber(buildSerialFromUtcDate(addMonthsToUtcDate(startDate, months)));
    },
  },
  {
    id: "eomonth",
    canonicalName: "EOMONTH",
    category: "date",
    localizedNames: {
      en: ["EOMONTH"],
      fr: ["FIN.MOIS"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 2) return new SpreadsheetError(ErrorType.VALUE);
      const startDate = getWholeDateArg(evaluate(args[0], ctx), ctx);
      if (isError(startDate)) return startDate;
      const months = getCountArg(evaluate(args[1], ctx), ctx);
      if (isError(months)) return months;
      return ctx.numeric.fromNumber(buildSerialFromUtcDate(getEndOfMonthUtcDate(startDate, months)));
    },
  },
  {
    id: "weeknum",
    canonicalName: "WEEKNUM",
    category: "date",
    localizedNames: {
      en: ["WEEKNUM"],
      fr: ["NO.SEMAINE"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length < 1 || args.length > 2) return new SpreadsheetError(ErrorType.VALUE);
      const serial = getWholeDateSerialArg(evaluate(args[0], ctx), ctx);
      if (isError(serial)) return serial;
      const returnType = args.length === 2
        ? getCountArg(evaluate(args[1], ctx), ctx)
        : 1;
      if (isError(returnType)) return returnType;
      const weekNumber = getWeekNumber(serial, returnType);
      if (isError(weekNumber)) return weekNumber;
      return ctx.numeric.fromNumber(weekNumber);
    },
  },
  {
    id: "isoweeknum",
    canonicalName: "ISOWEEKNUM",
    category: "date",
    localizedNames: {
      en: ["ISOWEEKNUM"],
      fr: ["NO.SEMAINE.ISO"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
      const date = getWholeDateArg(evaluate(args[0], ctx), ctx);
      if (isError(date)) return date;
      return ctx.numeric.fromNumber(getIsoWeekNumber(date));
    },
  },
];
