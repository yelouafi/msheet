import type { FormulaFunctionLocaleBundle } from "@msheet/formula/function-locale-bundle";

export const EN_ARRAY_FORMULA_FUNCTION_LOCALE_BUNDLE: FormulaFunctionLocaleBundle = {
  locale: "en",
  functions: {
    randarray: {
      parameters: {
        rows: "rows",
        columns: "columns",
        min: "min",
        max: "max",
        whole_number: "whole_number",
      },
    },
    sequence: {
      parameters: {
        rows: "rows",
        columns: "columns",
        start: "start",
        step: "step",
      },
    },
    expand: {
      parameters: {
        array: "array",
        rows: "rows",
        columns: "columns",
        pad_with: "pad_with",
      },
    },
    transpose: {
      parameters: {
        array: "array",
      },
    },
    tocol: {
      parameters: {
        array: "array",
        ignore: "ignore",
        scan_by_column: "scan_by_column",
      },
    },
    torow: {
      parameters: {
        array: "array",
        ignore: "ignore",
        scan_by_column: "scan_by_column",
      },
    },
    wraprows: {
      parameters: {
        vector: "vector",
        wrap_count: "wrap_count",
        pad_with: "pad_with",
      },
    },
    wrapcols: {
      parameters: {
        vector: "vector",
        wrap_count: "wrap_count",
        pad_with: "pad_with",
      },
    },
    makearray: {
      parameters: {
        rows: "rows",
        columns: "columns",
        lambda: "lambda",
      },
    },
    byrow: {
      parameters: {
        array: "array",
        lambda: "lambda",
      },
    },
    bycol: {
      parameters: {
        array: "array",
        lambda: "lambda",
      },
    },
    map: {
      parameters: {
        array1: "array1",
        lambda_or_array2: "lambda_or_array2",
      },
    },
    reduce: {
      parameters: {
        initial_value: "initial_value",
        array: "array",
        lambda: "lambda",
      },
    },
    scan: {
      parameters: {
        initial_value: "initial_value",
        array: "array",
        lambda: "lambda",
      },
    },
    hstack: {
      parameters: {
        array1: "array1",
        array2: "array2",
      },
    },
    vstack: {
      parameters: {
        array1: "array1",
        array2: "array2",
      },
    },
    take: {
      parameters: {
        array: "array",
        rows: "rows",
        columns: "columns",
      },
    },
    drop: {
      parameters: {
        array: "array",
        rows: "rows",
        columns: "columns",
      },
    },
    choosecols: {
      parameters: {
        array: "array",
        col_num1: "col_num1",
        col_num2: "col_num2",
      },
    },
    chooserows: {
      parameters: {
        array: "array",
        row_num1: "row_num1",
        row_num2: "row_num2",
      },
    },
    filter: {
      parameters: {
        array: "array",
        include: "include",
        if_empty: "if_empty",
      },
    },
    sort: {
      parameters: {
        array: "array",
        sort_index: "sort_index",
        sort_order: "sort_order",
        by_col: "by_col",
      },
    },
    sortby: {
      parameters: {
        array: "array",
        by_array1: "by_array1",
        sort_order1: "sort_order1",
        by_array2: "by_array2",
        sort_order2: "sort_order2",
      },
    },
    unique: {
      parameters: {
        array: "array",
        by_col: "by_col",
        exactly_once: "exactly_once",
      },
    },
    munit: {
      parameters: {
        dimension: "dimension",
      },
    },
    trimrange: {
      parameters: {
        array: "array",
        trim_rows: "trim_rows",
        trim_cols: "trim_cols",
      },
    },
  },
};

export const FR_ARRAY_FORMULA_FUNCTION_LOCALE_BUNDLE: FormulaFunctionLocaleBundle = {
  locale: "fr",
  functions: {
    randarray: {
      displayName: "TABLEAU.ALEA",
      parseNames: ["TABLEAU.ALEAT"],
      parameters: {
        rows: "lignes",
        columns: "colonnes",
        min: "min",
        max: "max",
        whole_number: "nombre_entier",
      },
    },
    sequence: {
      displayName: "SEQUENCE",
      parameters: {
        rows: "lignes",
        columns: "colonnes",
        start: "debut",
        step: "etape",
      },
    },
    expand: {
      displayName: "ETENDRE",
      parameters: {
        array: "matrice",
        rows: "lignes",
        columns: "colonnes",
        pad_with: "remplir_avec",
      },
    },
    transpose: {
      displayName: "TRANSPOSE",
      parameters: {
        array: "matrice",
      },
    },
    tocol: {
      displayName: "DANSCOL",
      parameters: {
        array: "matrice",
        ignore: "ignorer",
        scan_by_column: "analyser_par_colonne",
      },
    },
    torow: {
      displayName: "DANSLIGNE",
      parameters: {
        array: "matrice",
        ignore: "ignorer",
        scan_by_column: "analyser_par_colonne",
      },
    },
    wraprows: {
      displayName: "ORGA.LIGNES",
      parameters: {
        vector: "vecteur",
        wrap_count: "nombre_enveloppe",
        pad_with: "remplir_avec",
      },
    },
    wrapcols: {
      displayName: "ORGA.COLS",
      parameters: {
        vector: "vecteur",
        wrap_count: "nombre_enveloppe",
        pad_with: "remplir_avec",
      },
    },
    makearray: {
      displayName: "MAKEARRAY",
      parameters: {
        rows: "lignes",
        columns: "colonnes",
        lambda: "lambda",
      },
    },
    byrow: {
      displayName: "BYROW",
      parameters: {
        array: "matrice",
        lambda: "lambda",
      },
    },
    bycol: {
      displayName: "BYCOL",
      parameters: {
        array: "matrice",
        lambda: "lambda",
      },
    },
    map: {
      displayName: "MAP",
      parameters: {
        array1: "matrice1",
        lambda_or_array2: "lambda_ou_matrice2",
      },
    },
    reduce: {
      displayName: "REDUCE",
      parameters: {
        initial_value: "valeur_initiale",
        array: "matrice",
        lambda: "lambda",
      },
    },
    scan: {
      displayName: "SCAN",
      parseNames: ["NUMERISER"],
      parameters: {
        initial_value: "valeur_initiale",
        array: "matrice",
        lambda: "lambda",
      },
    },
    hstack: {
      displayName: "ASSEMB.H",
      parameters: {
        array1: "matrice1",
        array2: "matrice2",
      },
    },
    vstack: {
      displayName: "ASSEMB.V",
      parameters: {
        array1: "matrice1",
        array2: "matrice2",
      },
    },
    take: {
      displayName: "PRENDRE",
      parameters: {
        array: "matrice",
        rows: "lignes",
        columns: "colonnes",
      },
    },
    drop: {
      displayName: "EXCLURE",
      parameters: {
        array: "matrice",
        rows: "lignes",
        columns: "colonnes",
      },
    },
    choosecols: {
      displayName: "CHOISIRCOLS",
      parameters: {
        array: "matrice",
        col_num1: "no_col1",
        col_num2: "no_col2",
      },
    },
    chooserows: {
      displayName: "CHOISIRLIGNES",
      parameters: {
        array: "matrice",
        row_num1: "no_lig1",
        row_num2: "no_lig2",
      },
    },
    filter: {
      displayName: "FILTRE",
      parameters: {
        array: "matrice",
        include: "inclure",
        if_empty: "si_vide",
      },
    },
    sort: {
      displayName: "TRIER",
      parameters: {
        array: "matrice",
        sort_index: "index_tri",
        sort_order: "ordre_tri",
        by_col: "par_col",
      },
    },
    sortby: {
      displayName: "TRIERPAR",
      parameters: {
        array: "matrice",
        by_array1: "par_matrice1",
        sort_order1: "ordre_tri1",
        by_array2: "par_matrice2",
        sort_order2: "ordre_tri2",
      },
    },
    unique: {
      displayName: "UNIQUE",
      parameters: {
        array: "matrice",
        by_col: "par_col",
        exactly_once: "exactement_une_fois",
      },
    },
    munit: {
      displayName: "MATRICE.UNITAIRE",
      parameters: {
        dimension: "dimension",
      },
    },
    trimrange: {
      displayName: "SUPPR.PLAGE",
      parameters: {
        array: "matrice",
        trim_rows: "supp_lignes",
        trim_cols: "supp_cols",
      },
    },
  },
};

export const ARRAY_FORMULA_FUNCTION_LOCALE_BUNDLES: readonly FormulaFunctionLocaleBundle[] = [
  EN_ARRAY_FORMULA_FUNCTION_LOCALE_BUNDLE,
  FR_ARRAY_FORMULA_FUNCTION_LOCALE_BUNDLE,
];
