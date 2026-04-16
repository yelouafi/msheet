import type { CellValue } from "../../core/types";
import type { FormulaFunctionDefinition } from "../function-definition";
import { SpreadsheetError, ErrorType, isError } from "../../core/errors";
import { coerceToNumeric } from "../coercion";
import { getCountArg } from "./shared";
import {
  buildDateSerial,
  buildDateSerialFromDate,
  buildDateTimeSerialFromDate,
  buildTimeSerial,
  getSerialDateParts,
} from "../../temporal";

const SECONDS_PER_DAY = 24 * 60 * 60;

function getSerialNumberArg(
  value: CellValue,
  ctx: Parameters<FormulaFunctionDefinition["impl"]>[1],
): number | SpreadsheetError {
  const numeric = coerceToNumeric(value, ctx.numeric);
  if (isError(numeric)) return numeric;
  return ctx.numeric.toApproxNumber(numeric);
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

function getEvaluationNow(
  ctx: Parameters<FormulaFunctionDefinition["impl"]>[1],
): Date {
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
];
