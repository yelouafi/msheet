import type {
  FormulaFunctionLocaleBundle,
  FormulaFunctionLocaleEntry,
} from "@msheet/formula/function-locale-bundle";
import { EN_FORMULA_FUNCTION_LOCALE_BUNDLE } from "@msheet/formula/function-locales/en";
import { STATISTICS_FUNCTIONS } from "../functions";
import { STATISTICS_FORMULA_FUNCTION_SIGNATURES } from "../signatures";

const EN_DISPLAY_NAMES: Readonly<Record<string, string>> = Object.fromEntries(
  STATISTICS_FUNCTIONS.map((definition) => [definition.id, definition.canonicalName]),
);

function buildStatisticsLocaleFunctions(): Readonly<Record<string, FormulaFunctionLocaleEntry>> {
  return Object.fromEntries(
    Object.entries(STATISTICS_FORMULA_FUNCTION_SIGNATURES).map(([functionId, signature]) => {
      const baseEntry = EN_FORMULA_FUNCTION_LOCALE_BUNDLE.functions[functionId];
      return [
        functionId,
        {
          displayName: EN_DISPLAY_NAMES[functionId],
          ...baseEntry,
          parameters: {
            ...Object.fromEntries(
              signature.parameters.map((parameter) => [parameter.id, parameter.id]),
            ),
            ...baseEntry?.parameters,
          },
        },
      ];
    }),
  );
}

export const EN_STATISTICS_FORMULA_FUNCTION_LOCALE_BUNDLE: FormulaFunctionLocaleBundle = {
  locale: "en",
  functions: buildStatisticsLocaleFunctions(),
};
