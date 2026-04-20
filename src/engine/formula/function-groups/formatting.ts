import type { FormulaFunctionDefinition } from "../function-definition";
import type { CellValue } from "../../core/types";
import { SpreadsheetError, ErrorType, isError } from "../../core/errors";
import { liftBinary, liftTernary } from "../array-lifting";
import { coerceScalarToNumeric, coerceScalarToText } from "../coercion";
import { isTruthyCellValue } from "../coercion";
import { formatCellScalarValue } from "../../display-format";
import { numberBackend } from "../../numeric";
import type { FormulaResult } from "../reference-value";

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

type FormattingEvalContext = Parameters<FormulaFunctionDefinition["impl"]>[1];

function getScalarApproxNumberArg(
  value: CellValue,
  ctx: FormattingEvalContext,
): number | SpreadsheetError {
  const numeric = coerceScalarToNumeric(value, ctx.numeric);
  if (isError(numeric)) return numeric;
  return ctx.numeric.toApproxNumber(numeric);
}

function getScalarCountArg(
  value: CellValue,
  ctx: FormattingEvalContext,
): number | SpreadsheetError {
  const approxValue = getScalarApproxNumberArg(value, ctx);
  if (isError(approxValue)) return approxValue;
  return Math.trunc(approxValue);
}

function liftFormattingBinary(
  first: FormulaResult,
  second: FormulaResult,
  mapCell: (first: CellValue, second: CellValue) => CellValue,
) {
  return liftBinary(first, second, (firstCell, secondCell) => mapCell(firstCell, secondCell));
}

function liftFormattingTernary(
  first: FormulaResult,
  second: FormulaResult,
  third: FormulaResult,
  mapCell: (first: CellValue, second: CellValue, third: CellValue) => CellValue,
) {
  return liftTernary(
    first,
    second,
    third,
    (firstCell, secondCell, thirdCell) => mapCell(firstCell, secondCell, thirdCell),
  );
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
      const formatResult = evaluate(args[1], ctx);

      return liftFormattingBinary(valueResult, formatResult, (valueCell, formatCell) => {
        const numeric = coerceScalarToNumeric(valueCell, ctx.numeric);
        if (isError(numeric)) return numeric;
        const formatText = coerceScalarToText(formatCell, ctx.numeric);
        const serialNumber = ctx.numeric.toApproxNumber(numeric);
        return formatCellScalarValue(
          numberBackend.fromNumber(serialNumber),
          { displayFormat: formatText },
        );
      });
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
      const valueResult = evaluate(args[0], ctx);
      const decimalsResult = args.length === 2 ? evaluate(args[1], ctx) : ctx.numeric.fromNumber(2);

      return liftFormattingBinary(valueResult, decimalsResult, (valueCell, decimalsCell) => {
        const value = getScalarApproxNumberArg(valueCell, ctx);
        if (isError(value)) return value;
        const decimals = getScalarCountArg(decimalsCell, ctx);
        if (isError(decimals)) return decimals;
        const formatted = formatFixed(value, decimals, false);
        return formatted.startsWith("-") ? "($" + formatted.slice(1) + ")" : "$" + formatted;
      });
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
      const valueResult = evaluate(args[0], ctx);
      const decimalsResult = args.length >= 2 ? evaluate(args[1], ctx) : ctx.numeric.fromNumber(2);
      const noCommasResult = args.length >= 3 ? evaluate(args[2], ctx) : false;

      return liftFormattingTernary(
        valueResult,
        decimalsResult,
        noCommasResult,
        (valueCell, decimalsCell, noCommasCell) => {
          const value = getScalarApproxNumberArg(valueCell, ctx);
          if (isError(value)) return value;
          const decimals = getScalarCountArg(decimalsCell, ctx);
          if (isError(decimals)) return decimals;
          return formatFixed(value, decimals, isTruthyCellValue(noCommasCell, ctx.numeric));
        },
      );
    },
  },
];
