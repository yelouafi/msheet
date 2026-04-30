import type { FormulaFunctionLocaleBundle } from "@msheet/formula/function-locale-bundle";

export const FR_AGGREGATES_FORMULA_FUNCTION_LOCALE_BUNDLE: FormulaFunctionLocaleBundle = {
  locale: "fr",
  functions: {
    aggregate: {
      displayName: "AGREGAT",
      parameters: {
        function_num: "no_fonction",
        options: "options",
        ref1: "ref1",
        ref2: "ref2",
      },
    },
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
    averagea: {
      displayName: "MOYENNEA",
      parameters: {
        value1: "valeur1",
        value2: "valeur2",
      },
    },
    count: {
      displayName: "NB",
      parameters: {
        value1: "valeur1",
        value2: "valeur2",
      },
    },
    counta: {
      displayName: "NBVAL",
      parameters: {
        value1: "valeur1",
        value2: "valeur2",
      },
    },
    countblank: {
      displayName: "NB.VIDE",
      parameters: {
        range: "plage",
      },
    },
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
    large: {
      displayName: "GRANDE.VALEUR",
      parameters: {
        array: "matrice",
        k: "k",
      },
    },
    max: {
      displayName: "MAX",
      parameters: {
        number1: "nombre1",
        number2: "nombre2",
      },
    },
    maxa: {
      displayName: "MAXA",
      parameters: {
        value1: "valeur1",
        value2: "valeur2",
      },
    },
    maxifs: {
      displayName: "MAX.SI.ENS",
      parameters: {
        max_range: "plage_max",
        criteria_range1: "plage_critere1",
        criteria1: "critere1",
        criteria_range2: "plage_critere2",
        criteria2: "critere2",
      },
    },
    median: {
      displayName: "MEDIANE",
      parameters: {
        number1: "nombre1",
        number2: "nombre2",
      },
    },
    min: {
      displayName: "MIN",
      parameters: {
        number1: "nombre1",
        number2: "nombre2",
      },
    },
    mina: {
      displayName: "MINA",
      parameters: {
        value1: "valeur1",
        value2: "valeur2",
      },
    },
    minifs: {
      displayName: "MIN.SI.ENS",
      parameters: {
        min_range: "plage_min",
        criteria_range1: "plage_critere1",
        criteria1: "critere1",
        criteria_range2: "plage_critere2",
        criteria2: "critere2",
      },
    },
    mode: {
      displayName: "MODE",
      parameters: {
        number1: "nombre1",
        number2: "nombre2",
      },
    },
    "mode.sngl": {
      displayName: "MODE.SIMPLE",
      parameters: {
        number1: "nombre1",
        number2: "nombre2",
      },
    },
    percentof: {
      displayName: "POURCENT.DE",
      parseNames: ["PERCENTOF"],
      parameters: {
        subset: "sous_ensemble",
        total: "total",
      },
    },
    product: {
      displayName: "PRODUIT",
      parameters: {
        number1: "nombre1",
        number2: "nombre2",
      },
    },
    rank: {
      displayName: "RANG",
      parameters: {
        number: "nombre",
        ref: "ref",
        order: "ordre",
      },
    },
    "rank.avg": {
      displayName: "RANG.MOYEN",
      parameters: {
        number: "nombre",
        ref: "ref",
        order: "ordre",
      },
    },
    "rank.eq": {
      displayName: "RANG.EGAL",
      parameters: {
        number: "nombre",
        ref: "ref",
        order: "ordre",
      },
    },
    small: {
      displayName: "PETITE.VALEUR",
      parameters: {
        array: "matrice",
        k: "k",
      },
    },
    subtotal: {
      displayName: "SOUS.TOTAL",
      parameters: {
        function_num: "no_fonction",
        ref1: "ref1",
        ref2: "ref2",
      },
    },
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
    sumproduct: {
      displayName: "SOMMEPROD",
      parameters: {
        array1: "matrice1",
        array2: "matrice2",
      },
    },
  },
};
