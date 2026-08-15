import type {
  FormulaFunctionLocaleBundle,
  FormulaFunctionLocaleEntry,
} from "@msheet/formula/function-locale-bundle";
import { MATH_FORMULA_FUNCTION_SIGNATURES } from "../signatures";

function buildMathLocaleFunctions(): Readonly<Record<string, FormulaFunctionLocaleEntry>> {
  return Object.fromEntries(
    Object.entries(MATH_FORMULA_FUNCTION_SIGNATURES).map(([functionId, signature]) => [
      functionId,
      {
        parameters: Object.fromEntries(
          signature.parameters.map((parameter) => [parameter.id, parameter.id]),
        ),
      },
    ]),
  );
}

const EN_MATH_FORMULA_FUNCTIONS = buildMathLocaleFunctions();

export const EN_MATH_FORMULA_FUNCTION_LOCALE_BUNDLE: FormulaFunctionLocaleBundle = {
  locale: "en",
  functions: {
    ...EN_MATH_FORMULA_FUNCTIONS,
    ceiling_math: {
      ...EN_MATH_FORMULA_FUNCTIONS.ceiling_math,
      parseNames: ["CEILING.MATHS"],
    },
  },
};
