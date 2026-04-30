import type { FormulaFunctionLocaleBundle } from "@msheet/formula/function-locale-bundle";

export const FR_LOGICAL_FORMULA_FUNCTION_LOCALE_BUNDLE: FormulaFunctionLocaleBundle = {
  locale: "fr",
  functions: {
    "and": {
      displayName: "ET",
      parameters: {
        logical1: "logique1",
        logical2: "logique2",
      },
    },
    "false": { displayName: "FAUX" },
    "if": {
      displayName: "SI",
      parameters: {
        logical_test: "test_logique",
        value_if_true: "valeur_si_vrai",
        value_if_false: "valeur_si_faux",
      },
    },
    "iferror": {
      displayName: "SIERREUR",
      parameters: {
        value: "valeur",
        value_if_error: "valeur_si_erreur",
      },
    },
    "ifna": {
      displayName: "SI.NON.DISP",
      parameters: {
        value: "valeur",
        value_if_na: "valeur_si_na",
      },
    },
    "not": {
      displayName: "NON",
      parameters: {
        logical: "logique",
      },
    },
    "or": {
      displayName: "OU",
      parameters: {
        logical1: "logique1",
        logical2: "logique2",
      },
    },
    "true": { displayName: "VRAI" },
  },
};
