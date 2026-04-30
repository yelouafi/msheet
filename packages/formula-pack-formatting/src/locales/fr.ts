import type { FormulaFunctionLocaleBundle } from "@msheet/formula/function-locale-bundle";

export const FR_FORMATTING_FORMULA_FUNCTION_LOCALE_BUNDLE: FormulaFunctionLocaleBundle = {
  locale: "fr",
  functions: {
    TEXT: {
      displayName: "TEXTE",
      parameters: {
        value: "valeur",
        format_text: "texte_format",
      },
    },
    DOLLAR: {
      displayName: "FRANC",
      parameters: {
        number: "nombre",
        decimals: "decimales",
      },
    },
    FIXED: {
      displayName: "CTXT",
      parameters: {
        number: "nombre",
        decimals: "decimales",
        no_commas: "pas_de_virgules",
      },
    },
  },
};
