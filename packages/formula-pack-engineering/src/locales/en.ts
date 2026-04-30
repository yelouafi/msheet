import type {
  FormulaFunctionLocaleBundle,
  FormulaFunctionLocaleEntry,
} from "@msheet/formula/function-locale-bundle";
import { ENGINEERING_FORMULA_FUNCTION_SIGNATURES } from "../signatures";

function buildEngineeringLocaleFunctions(): Readonly<Record<string, FormulaFunctionLocaleEntry>> {
  return Object.fromEntries(
    Object.entries(ENGINEERING_FORMULA_FUNCTION_SIGNATURES).map(([functionId, signature]) => [
      functionId,
      {
        parameters: Object.fromEntries(
          signature.parameters.map((parameter) => [parameter.id, parameter.id]),
        ),
      },
    ]),
  );
}

export const EN_ENGINEERING_FORMULA_FUNCTION_LOCALE_BUNDLE: FormulaFunctionLocaleBundle = {
  locale: "en",
  functions: buildEngineeringLocaleFunctions(),
};
