import type { FormulaFunctionLocaleBundle } from "@msheet/formula/function-locale-bundle";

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
