import {ErrorType, SpreadsheetError, isError} from "@msheet/core/errors";
import type { CellValue } from "@msheet/core/types";
import type {
  FormulaFunctionDefinition,
  FormulaFunctionParameter,
} from "@msheet/formula/function-definition";
import { coerceScalarToText, coerceScalarToLogical } from "@msheet/formula/coercion";
import { formatCellScalarValue } from "@msheet/formula/display-format";
import { formatNumericForDisplay, formatRoundedNumber, numberBackend } from "@msheet/core/numeric";
import {
  defineVectorizedFormulaFunction,
  type VectorizedFormulaFunctionArgument,
} from "@msheet/formula/function-runner";

function formatFixed(value: number, decimals: number, noCommas: boolean, ctx: FormattingEvalContext): string | SpreadsheetError {
  if (decimals > 127) return new SpreadsheetError(ErrorType.VALUE);
  // Negative places round the decimal to the left before rendering a standard
  // integer format. Positive places go directly through the same cell renderer.
  const rounded = decimals < 0
    ? Math.sign(value) * Number(formatRoundedNumber(Math.abs(value), decimals, 1))
    : value;
  const pattern = (noCommas || !ctx.conversion.thousandsSeparator ? "0" : "#,##0")
    + (decimals > 0 ? "." + "0".repeat(decimals) : "");
  return formatNumericForDisplay(numberBackend.fromNumber(rounded), pattern, ctx.conversion);
}

function capFormattedText(text: string): string | SpreadsheetError {
  return text.length > 255 ? new SpreadsheetError(ErrorType.VALUE) : text;
}

type FormattingEvalContext = Parameters<FormulaFunctionDefinition["impl"]>[1];
type FormattingFunctionBase = Omit<FormulaFunctionDefinition, "impl" | "parameters">;

function defineVectorizedFormattingFunction(
  definition: FormattingFunctionBase & {
    parameters?: readonly FormulaFunctionParameter[];
    propagateErrors?: boolean;
  },
  implementation: (
    args: readonly VectorizedFormulaFunctionArgument[],
    ctx: FormattingEvalContext,
  ) => CellValue,
): FormulaFunctionDefinition {
  return defineVectorizedFormulaFunction<FormattingEvalContext>(definition, implementation);
}

export const FORMATTING_FUNCTIONS: FormulaFunctionDefinition[] = [
  defineVectorizedFormattingFunction(
    {
      id: "TEXT",
      canonicalName: "TEXT",
      category: "text",
      parameters: [{ kind: "approx-number" }, { kind: "scalar" }],
      propagateErrors: false,
    },
    ([value, format], ctx) => {
      const formatText = coerceScalarToText(format as CellValue, ctx);
      return formatCellScalarValue(
        numberBackend.fromNumber(value as number),
        { displayFormat: formatText },
      );
    },
  ),
  defineVectorizedFormattingFunction(
    {
      id: "DOLLAR",
      canonicalName: "DOLLAR",
      category: "text",
      parameters: [
        { kind: "approx-number" },
        { kind: "count", optional: true, defaultValue: 2 },
      ],
    },
    ([value, decimals], ctx) => {
      const formatted = formatFixed(Math.abs(value as number), decimals as number, false, ctx);
      if (isError(formatted)) return formatted;
      const currencyText = ctx.conversion.currencySymbol + formatted;
      return capFormattedText((value as number) < 0 ? "(" + currencyText + ")" : currencyText);
    },
  ),
  defineVectorizedFormattingFunction(
    {
      id: "FIXED",
      canonicalName: "FIXED",
      category: "text",
      parameters: [
        { kind: "approx-number" },
        { kind: "count", optional: true, defaultValue: 2 },
        { kind: "scalar", optional: true },
      ],
      propagateErrors: false,
    },
    ([value, decimals, noCommas], ctx) => {
      const logical = coerceScalarToLogical(noCommas as CellValue);
      if (isError(logical)) return logical;
      const formatted = formatFixed(value as number, decimals as number, logical, ctx);
      return isError(formatted) ? formatted : capFormattedText(formatted);
    },
  ),
];
