import type { FormulaFunctionDefinition } from "../function-definition";
import { SpreadsheetError, ErrorType, isError } from "../../core/errors";
import { coerceToNumeric, coerceToText } from "../coercion";
import { isTruthyValue } from "../coercion";
import { formatCellScalarValue } from "../../display-format";
import { numberBackend } from "../../numeric";

function roundHalfAwayFromZero(value: number, decimals: number): number {
  if (decimals >= 0) {
    const factor = Math.pow(10, decimals);
    return Math.sign(value) * Math.round(Math.abs(value) * factor) / factor;
  }
  const factor = Math.pow(10, -decimals);
  return Math.sign(value) * Math.round(Math.abs(value) / factor) * factor;
}

function addThousandsSeparators(intPart: string): string {
  let result = "";
  const start = intPart.startsWith("-") ? 1 : 0;
  const digits = intPart.slice(start);
  const mod = digits.length % 3;
  for (let i = 0; i < digits.length; i++) {
    if (i > 0 && (i - mod + 3) % 3 === 0) result += ",";
    result += digits[i];
  }
  return intPart.slice(0, start) + result;
}

function formatFixed(value: number, decimals: number, noCommas: boolean): string {
  const rounded = roundHalfAwayFromZero(value, decimals);
  const clampedDecimals = Math.max(0, decimals);
  const raw = Math.abs(rounded).toFixed(clampedDecimals);
  const [intPart, fracPart] = raw.split(".");
  const sign = rounded < 0 ? "-" : "";
  const formattedInt = noCommas ? intPart! : addThousandsSeparators(intPart!);
  return fracPart !== undefined
    ? `${sign}${formattedInt}.${fracPart}`
    : `${sign}${formattedInt}`;
}

export const FORMATTING_FUNCTIONS: FormulaFunctionDefinition[] = [
  {
    id: "TEXT",
    canonicalName: "TEXT",
    category: "text",
    localizedNames: {
      en: ["TEXT"],
      fr: ["TEXTE"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 2) return new SpreadsheetError(ErrorType.VALUE);
      const valueResult = evaluate(args[0], ctx);
      if (isError(valueResult)) return valueResult;
      const formatResult = evaluate(args[1], ctx);
      if (isError(formatResult)) return formatResult;
      const numeric = coerceToNumeric(valueResult, ctx.numeric);
      if (isError(numeric)) return numeric;
      const formatText = coerceToText(formatResult, ctx.numeric);
      const serialNumber = ctx.numeric.toApproxNumber(numeric);
      return formatCellScalarValue(
        numberBackend.fromNumber(serialNumber),
        { displayFormat: formatText },
      );
    },
  },
  {
    id: "DOLLAR",
    canonicalName: "DOLLAR",
    category: "text",
    localizedNames: {
      en: ["DOLLAR"],
      fr: ["FRANC"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length < 1 || args.length > 2) return new SpreadsheetError(ErrorType.VALUE);
      const numericResult = coerceToNumeric(evaluate(args[0], ctx), ctx.numeric);
      if (isError(numericResult)) return numericResult;
      const value = ctx.numeric.toApproxNumber(numericResult);
      const decimals = args.length === 2
        ? (() => {
          const d = coerceToNumeric(evaluate(args[1], ctx), ctx.numeric);
          if (isError(d)) return d;
          return Math.trunc(ctx.numeric.toApproxNumber(d));
        })()
        : 2;
      if (isError(decimals)) return decimals;
      const formatted = formatFixed(value, decimals, false);
      return formatted.startsWith("-") ? "($" + formatted.slice(1) + ")" : "$" + formatted;
    },
  },
  {
    id: "FIXED",
    canonicalName: "FIXED",
    category: "text",
    localizedNames: {
      en: ["FIXED"],
      fr: ["CTXT"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length < 1 || args.length > 3) return new SpreadsheetError(ErrorType.VALUE);
      const numericResult = coerceToNumeric(evaluate(args[0], ctx), ctx.numeric);
      if (isError(numericResult)) return numericResult;
      const value = ctx.numeric.toApproxNumber(numericResult);
      const decimals = args.length >= 2
        ? (() => {
          const d = coerceToNumeric(evaluate(args[1], ctx), ctx.numeric);
          if (isError(d)) return d;
          return Math.trunc(ctx.numeric.toApproxNumber(d));
        })()
        : 2;
      if (isError(decimals)) return decimals;
      const noCommas = args.length >= 3
        ? isTruthyValue(evaluate(args[2], ctx), ctx.numeric)
        : false;
      return formatFixed(value, decimals, noCommas);
    },
  },
];
