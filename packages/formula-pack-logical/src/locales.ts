import type { FormulaFunctionLocaleBundle } from "@msheet/formula/function-locale-bundle";

export const EN_LOGICAL_FORMULA_FUNCTION_LOCALE_BUNDLE: FormulaFunctionLocaleBundle = {
  locale: "en",
  functions: {
    "and": {
      parameters: {
        logical1: "logical1",
        logical2: "logical2",
      },
    },
    "if": {
      parameters: {
        logical_test: "logical_test",
        value_if_true: "value_if_true",
        value_if_false: "value_if_false",
      },
    },
    "iferror": {
      parameters: {
        value: "value",
        value_if_error: "value_if_error",
      },
    },
    "ifna": {
      parameters: {
        value: "value",
        value_if_na: "value_if_na",
      },
    },
    "not": {
      parameters: {
        logical: "logical",
      },
    },
    "or": {
      parameters: {
        logical1: "logical1",
        logical2: "logical2",
      },
    },
  },
};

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

export const LOGICAL_FORMULA_FUNCTION_LOCALE_BUNDLES: readonly FormulaFunctionLocaleBundle[] = [
  EN_LOGICAL_FORMULA_FUNCTION_LOCALE_BUNDLE,
  FR_LOGICAL_FORMULA_FUNCTION_LOCALE_BUNDLE,
];
