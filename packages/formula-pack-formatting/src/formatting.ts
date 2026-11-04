import {isError} from "@msheet/core/errors";
import type { CellValue } from "@msheet/core/types";
import type {
  FormulaFunctionDefinition,
  FormulaFunctionParameter,
} from "@msheet/formula/function-definition";
import { coerceScalarToText, coerceScalarToLogical } from "@msheet/formula/coercion";
import { formatCellScalarValue } from "@msheet/formula/display-format";
import { numberBackend } from "@msheet/core/numeric";
import {
  defineVectorizedFormulaFunction,
  type VectorizedFormulaFunctionArgument,
} from "@msheet/formula/function-runner";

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
      const formatText = coerceScalarToText(format as CellValue, ctx.numeric);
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
    ([value, decimals]) => {
      const formatted = formatFixed(value as number, decimals as number, false);
      return formatted.startsWith("-") ? "($" + formatted.slice(1) + ")" : "$" + formatted;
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
    ([value, decimals, noCommas]) => {
      const logical = coerceScalarToLogical(noCommas as CellValue);
      if (isError(logical)) return logical;
      return formatFixed(value as number, decimals as number, logical);
    },
  ),
];
