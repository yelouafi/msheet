import type { FormulaFunctionLocaleBundle } from "@msheet/formula/function-locale-bundle";

export const FR_MATRIX_ALGEBRA_FORMULA_FUNCTION_LOCALE_BUNDLE: FormulaFunctionLocaleBundle = {
  locale: "fr",
  functions: {
    mdeterm: {
      displayName: "DETERMAT",
      parameters: {
        array: "matrice",
      },
    },
    minverse: {
      displayName: "INVERSEMAT",
      parameters: {
        array: "matrice",
      },
    },
    mmult: {
      displayName: "PRODUITMAT",
      parameters: {
        array1: "matrice1",
        array2: "matrice2",
      },
    },
  },
};
