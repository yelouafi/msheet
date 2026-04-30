import type { FormulaFunctionLocaleBundle } from "@msheet/formula/function-locale-bundle";

export const EN_FORMATTING_FORMULA_FUNCTION_LOCALE_BUNDLE: FormulaFunctionLocaleBundle = {
  locale: "en",
  functions: {
    TEXT: {
      parameters: {
        value: "value",
        format_text: "format_text",
      },
    },
    DOLLAR: {
      parameters: {
        number: "number",
        decimals: "decimals",
      },
    },
    FIXED: {
      parameters: {
        number: "number",
        decimals: "decimals",
        no_commas: "no_commas",
      },
    },
  },
};
