import type { FormulaFunctionLocaleBundle } from "@msheet/formula/function-locale-bundle";

export const FR_AGGREGATES_FORMULA_FUNCTION_LOCALE_BUNDLE: FormulaFunctionLocaleBundle = {
  locale: "fr",
  functions: {
    aggregate: { displayName: "AGREGAT" },
    average: {
      displayName: "MOYENNE",
      parameters: {
        number1: "nombre1",
        number2: "nombre2",
      },
    },
    averageif: {
      displayName: "MOYENNE.SI",
      parameters: {
        range: "plage",
        criteria: "critere",
        average_range: "plage_moyenne",
      },
    },
    averageifs: {
      displayName: "MOYENNE.SI.ENS",
      parameters: {
        average_range: "plage_moyenne",
        criteria_range1: "plage_critere1",
        criteria1: "critere1",
        criteria_range2: "plage_critere2",
        criteria2: "critere2",
      },
    },
    count: {
      displayName: "NB",
      parameters: {
        value1: "valeur1",
        value2: "valeur2",
      },
    },
    counta: { displayName: "NBVAL" },
    countblank: { displayName: "NB.VIDE" },
    countif: {
      displayName: "NB.SI",
      parameters: {
        range: "plage",
        criteria: "critere",
      },
    },
    countifs: {
      displayName: "NB.SI.ENS",
      parameters: {
        criteria_range1: "plage_critere1",
        criteria1: "critere1",
        criteria_range2: "plage_critere2",
        criteria2: "critere2",
      },
    },
    large: { displayName: "GRANDE.VALEUR" },
    maxifs: { displayName: "MAX.SI.ENS" },
    median: { displayName: "MEDIANE" },
    minifs: { displayName: "MIN.SI.ENS" },
    "mode.sngl": { displayName: "MODE.SIMPLE" },
    product: { displayName: "PRODUIT" },
    rank: { displayName: "RANG" },
    "rank.avg": { displayName: "RANG.MOYEN" },
    "rank.eq": { displayName: "RANG.EGAL" },
    small: { displayName: "PETITE.VALEUR" },
    subtotal: { displayName: "SOUS.TOTAL" },
    sum: {
      displayName: "SOMME",
      parameters: {
        number1: "nombre1",
        number2: "nombre2",
      },
    },
    sumif: {
      displayName: "SOMME.SI",
      parameters: {
        range: "plage",
        criteria: "critere",
        sum_range: "somme_plage",
      },
    },
    sumifs: {
      displayName: "SOMME.SI.ENS",
      parameters: {
        sum_range: "plage_somme",
        criteria_range1: "plage_critere1",
        criteria1: "critere1",
        criteria_range2: "plage_critere2",
        criteria2: "critere2",
      },
    },
    sumproduct: { displayName: "SOMMEPROD" },
  },
};
