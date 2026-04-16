import type { CellValue } from "../../core/types";
import type { FormulaFunctionDefinition } from "../function-definition";
import { SpreadsheetError, ErrorType, isError } from "../../core/errors";
import { coerceToNumeric } from "../coercion";
import { getCountArg } from "./shared";
import { buildDateSerial, buildTimeSerial, getSerialDateParts } from "../../temporal";

const SECONDS_PER_DAY = 24 * 60 * 60;

function getSerialNumberArg(
  value: CellValue,
  ctx: Parameters<FormulaFunctionDefinition["impl"]>[1],
): number | SpreadsheetError {
  const numeric = coerceToNumeric(value, ctx.numeric);
  if (isError(numeric)) return numeric;
  return ctx.numeric.toApproxNumber(numeric);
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
];
