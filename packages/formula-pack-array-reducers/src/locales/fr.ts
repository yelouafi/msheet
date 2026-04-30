import type { FormulaFunctionLocaleBundle } from "@msheet/formula/function-locale-bundle";

export const FR_ARRAY_REDUCERS_FORMULA_FUNCTION_LOCALE_BUNDLE: FormulaFunctionLocaleBundle = {
  locale: "fr",
  functions: {
    array_constrain: {
      parameters: {
        input_range: "plage_entree",
        num_rows: "nb_lignes",
        num_cols: "nb_colonnes",
      },
    },
    flatten: {
      parameters: {
        range1: "plage1",
        range2: "plage2",
      },
    },
    frequency: {
      displayName: "FREQUENCE",
      parameters: {
        data_array: "matrice_donnees",
        bins_array: "matrice_intervalles",
      },
    },
    sumx2my2: {
      displayName: "SOMME.X2MY2",
      parameters: {
        array_x: "matrice_x",
        array_y: "matrice_y",
      },
    },
    sumx2py2: {
      displayName: "SOMME.X2PY2",
      parameters: {
        array_x: "matrice_x",
        array_y: "matrice_y",
      },
    },
    sumxmy2: {
      displayName: "SOMME.XMY2",
      parameters: {
        array_x: "matrice_x",
        array_y: "matrice_y",
      },
    },
  },
};
