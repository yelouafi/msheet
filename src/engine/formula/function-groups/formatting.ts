import type { CellValue } from "../../core/types";
import type {
  FormulaFunctionDefinition,
  FormulaFunctionParameter,
} from "../function-definition";
import { coerceScalarToText } from "../coercion";
import { isTruthyCellValue } from "../coercion";
import { formatCellScalarValue } from "../../display-format";
import { numberBackend } from "../../numeric";
import {
  createVectorizedFunctionImplementation,
  type VectorizedFormulaFunctionArgument,
} from "../function-runner";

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
  const { parameters = [], propagateErrors, ...baseDefinition } = definition;
  return {
    ...baseDefinition,
    parameters,
    impl: createVectorizedFunctionImplementation({
      parameters,
      propagateErrors,
      implementation: (args, ctx) => implementation(args, ctx as FormattingEvalContext),
    }),
  };
}

export const FORMATTING_FUNCTIONS: FormulaFunctionDefinition[] = [
  defineVectorizedFormattingFunction(
    {
      id: "TEXT",
      canonicalName: "TEXT",
      category: "text",
      localizedNames: {
        en: ["TEXT"],
        fr: ["TEXTE"],
      },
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
      localizedNames: {
        en: ["DOLLAR"],
        fr: ["FRANC"],
      },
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
      localizedNames: {
        en: ["FIXED"],
        fr: ["CTXT"],
      },
      parameters: [
        { kind: "approx-number" },
        { kind: "count", optional: true, defaultValue: 2 },
        { kind: "scalar", optional: true },
      ],
      propagateErrors: false,
    },
    ([value, decimals, noCommas], ctx) => formatFixed(
      value as number,
      decimals as number,
      isTruthyCellValue(noCommas as CellValue, ctx.numeric),
    ),
  ),
];
