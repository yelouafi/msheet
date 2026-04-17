import type { CellValue } from "../../core/types";
import type { TemporalInputKind } from "../../temporal";
import type { FormulaFunctionDefinition } from "../function-definition";
import { SpreadsheetError, ErrorType, isError } from "../../core/errors";
import { liftUnary } from "../array-lifting";
import { coerceScalarToText, coerceToNumeric, coerceToText } from "../coercion";
import {
  isNumericValue,
  parseNumericInputWithSeparators,
} from "../../numeric";
import { parseTemporalInput } from "../../temporal";
import { getCountArg } from "./shared";

const MIN_RADIX = 2;
const MAX_RADIX = 36;
const MAX_BASE_VALUE = 2 ** 53;
const MAX_BASE_TEXT_LENGTH = 255;

function getBaseDigitValue(char: string): number {
  const code = char.charCodeAt(0);
  if (code >= 48 && code <= 57) return code - 48;
  if (code >= 65 && code <= 90) return code - 55;
  return -1;
}

function getTruncatedNumberArg(
  value: ReturnType<Parameters<FormulaFunctionDefinition["impl"]>[2]>,
  ctx: Parameters<FormulaFunctionDefinition["impl"]>[1],
): number | SpreadsheetError {
  const numeric = coerceToNumeric(value, ctx.numeric);
  if (isError(numeric)) return numeric;
  return Math.trunc(ctx.numeric.toApproxNumber(numeric));
}

function getRadixArg(
  value: ReturnType<Parameters<FormulaFunctionDefinition["impl"]>[2]>,
  ctx: Parameters<FormulaFunctionDefinition["impl"]>[1],
): number | SpreadsheetError {
  const radix = getCountArg(value, ctx);
  if (isError(radix)) return radix;
  if (radix < MIN_RADIX || radix > MAX_RADIX) {
    return new SpreadsheetError(ErrorType.NUM);
  }
  return radix;
}

function getBaseTextArg(
  value: ReturnType<Parameters<FormulaFunctionDefinition["impl"]>[2]>,
  ctx: Parameters<FormulaFunctionDefinition["impl"]>[1],
): string | SpreadsheetError {
  if (isError(value)) return value;
  const text = coerceToText(value, ctx.numeric).trim().toUpperCase();
  if (text.length === 0 || text.length > MAX_BASE_TEXT_LENGTH) {
    return new SpreadsheetError(ErrorType.VALUE);
  }
  return text;
}

function getTemporalValue(
  value: CellValue,
  ctx: Parameters<FormulaFunctionDefinition["impl"]>[1],
): { serialNumber: number; kind: TemporalInputKind } | SpreadsheetError {
  if (typeof value === "number") {
    return { serialNumber: value, kind: "date-time" };
  }
  if (isNumericValue(value)) {
    return {
      serialNumber: ctx.numeric.toApproxNumber(value),
      kind: "date-time",
    };
  }
  if (typeof value !== "string") {
    return new SpreadsheetError(ErrorType.VALUE);
  }

  const temporal = parseTemporalInput(
    value,
    ctx.locale,
    ctx.dateOrderPreference ?? "browser",
  );
  return temporal ?? new SpreadsheetError(ErrorType.VALUE);
}

function getTimeFraction(serialNumber: number): number {
  const wholeDays = Math.floor(serialNumber);
  return serialNumber - wholeDays;
}

function parseScalarValue(
  value: CellValue,
  ctx: Parameters<FormulaFunctionDefinition["impl"]>[1],
): CellValue {
  if (typeof value === "number" || isNumericValue(value)) return value;

  const text = coerceScalarToText(value, ctx.numeric);
  const numeric = parseNumericInputWithSeparators(text, {
    locale: ctx.locale,
    decimalSeparator: ctx.decimalSeparator,
    thousandsSeparator: ctx.thousandsSeparator,
  });
  if (numeric) return numeric;

  const temporal = parseTemporalInput(
    text,
    ctx.locale,
    ctx.dateOrderPreference ?? "browser",
  );
  if (temporal) return ctx.numeric.fromNumber(temporal.serialNumber);

  return new SpreadsheetError(ErrorType.VALUE);
}

export const CONVERSION_FUNCTIONS: FormulaFunctionDefinition[] = [
  {
    id: "base",
    canonicalName: "BASE",
    category: "conversion",
    localizedNames: {
      en: ["BASE"],
      fr: ["BASE"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length < 2 || args.length > 3) return new SpreadsheetError(ErrorType.VALUE);

      const number = getTruncatedNumberArg(evaluate(args[0], ctx), ctx);
      if (isError(number)) return number;
      const radix = getRadixArg(evaluate(args[1], ctx), ctx);
      if (isError(radix)) return radix;
      const minLength = args.length === 3
        ? getCountArg(evaluate(args[2], ctx), ctx)
        : 0;
      if (isError(minLength)) return minLength;

      if (number < 0 || number >= MAX_BASE_VALUE || minLength < 0 || minLength > MAX_BASE_TEXT_LENGTH) {
        return new SpreadsheetError(ErrorType.NUM);
      }

      const encoded = number.toString(radix).toUpperCase();
      return minLength > encoded.length
        ? encoded.padStart(minLength, "0")
        : encoded;
    },
  },
  {
    id: "decimal",
    canonicalName: "DECIMAL",
    category: "conversion",
    localizedNames: {
      en: ["DECIMAL"],
      fr: ["DECIMAL"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 2) return new SpreadsheetError(ErrorType.VALUE);

      const text = getBaseTextArg(evaluate(args[0], ctx), ctx);
      if (isError(text)) return text;
      const radix = getRadixArg(evaluate(args[1], ctx), ctx);
      if (isError(radix)) return radix;

      let result = 0;
      for (const char of text) {
        const digit = getBaseDigitValue(char);
        if (digit < 0 || digit >= radix) {
          return new SpreadsheetError(ErrorType.NUM);
        }
        result = (result * radix) + digit;
        if (!Number.isFinite(result) || result >= MAX_BASE_VALUE) {
          return new SpreadsheetError(ErrorType.NUM);
        }
      }

      return ctx.numeric.fromNumber(result);
    },
  },
  {
    id: "value",
    canonicalName: "VALUE",
    category: "conversion",
    localizedNames: {
      en: ["VALUE"],
      fr: ["CNUM"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
      const value = evaluate(args[0], ctx);
      return liftUnary(value, (cell) => parseScalarValue(cell, ctx));
    },
  },
  {
    id: "datevalue",
    canonicalName: "DATEVALUE",
    category: "conversion",
    localizedNames: {
      en: ["DATEVALUE"],
      fr: ["DATEVAL"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
      const value = evaluate(args[0], ctx);
      return liftUnary(value, (cell) => {
        const temporal = getTemporalValue(cell, ctx);
        if (isError(temporal)) return temporal;
        if (temporal.kind === "time") return new SpreadsheetError(ErrorType.VALUE);
        return ctx.numeric.fromNumber(Math.floor(temporal.serialNumber));
      });
    },
  },
  {
    id: "timevalue",
    canonicalName: "TIMEVALUE",
    category: "conversion",
    localizedNames: {
      en: ["TIMEVALUE"],
      fr: ["TEMPSVAL"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
      const value = evaluate(args[0], ctx);
      return liftUnary(value, (cell) => {
        const temporal = getTemporalValue(cell, ctx);
        if (isError(temporal)) return temporal;
        return ctx.numeric.fromNumber(getTimeFraction(temporal.serialNumber));
      });
    },
  },
];
