import type { FormulaFunctionLocaleBundle } from "@msheet/formula/function-locale-bundle";

export const FR_LOGICAL_FORMULA_FUNCTION_LOCALE_BUNDLE: FormulaFunctionLocaleBundle = {
  locale: "fr",
  functions: {
    let: {parameters: {name1: "nom1", value1: "valeur1", calculation: "calcul"}},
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
    "ifs": {
      displayName: "SI.CONDITIONS",
      parameters: {
        logical_test1: "test_logique1",
        value_if_true1: "valeur_si_vrai1",
        logical_test2: "test_logique2",
        value_if_true2: "valeur_si_vrai2",
      },
    },
    "lambda": {
      displayName: "LAMBDA",
      parameters: {
        parameter1: "parametre1",
        calculation: "calcul",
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
    "switch": {
      displayName: "SI.MULTIPLE",
      parameters: {
        expression: "expression",
        value1: "valeur1",
        result1: "resultat1",
        default_or_value2: "defaut_ou_valeur2",
        result2: "resultat2",
      },
    },
    "true": { displayName: "VRAI" },
    "xor": {
      displayName: "OU.EXCLUSIF",
      parameters: {
        logical1: "logique1",
        logical2: "logique2",
      },
    },
  },
};
