import type {
  FormulaFunctionLocaleBundle,
  FormulaFunctionLocaleEntry,
} from "@msheet/formula/function-locale-bundle";
import { FINANCIAL_FORMULA_FUNCTION_SIGNATURES } from "../signatures";

function buildFinancialLocaleFunctions(): Readonly<Record<string, FormulaFunctionLocaleEntry>> {
  return Object.fromEntries(
    Object.entries(FINANCIAL_FORMULA_FUNCTION_SIGNATURES).map(([functionId, signature]) => [
      functionId,
      {
        parameters: Object.fromEntries(
          signature.parameters.map((parameter) => [parameter.id, parameter.id]),
        ),
      },
    ]),
  );
}

export const EN_FINANCIAL_FORMULA_FUNCTION_LOCALE_BUNDLE: FormulaFunctionLocaleBundle = {
  locale: "en",
  functions: buildFinancialLocaleFunctions(),
};
