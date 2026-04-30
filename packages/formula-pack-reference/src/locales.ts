import type { FormulaFunctionLocaleBundle } from "@msheet/formula/function-locale-bundle";

export const EN_REFERENCE_FORMULA_FUNCTION_LOCALE_BUNDLE: FormulaFunctionLocaleBundle = {
  locale: "en",
  functions: {
    address: {
      parameters: {
        row_num: "row_num",
        col_num: "col_num",
        abs_num: "abs_num",
        a1: "a1",
        sheet_text: "sheet_text",
      },
    },
    choose: {
      parameters: {
        index_num: "index_num",
        value1: "value1",
        value2: "value2",
      },
    },
    column: {
      parameters: {
        ref: "reference",
      },
    },
    columns: {
      parameters: {
        array: "array",
      },
    },
    formulatext: {
      parameters: {
        ref: "reference",
      },
    },
    index: {
      parameters: {
        array: "array",
        row_num: "row_num",
        column_num: "column_num",
      },
    },
    indirect: {
      parameters: {
        ref_text: "ref_text",
        a1: "a1",
      },
    },
    lookup: {
      parameters: {
        lookup_value: "lookup_value",
        lookup_array: "lookup_array",
        return_array: "return_array",
      },
    },
    offset: {
      parameters: {
        reference: "reference",
        rows: "rows",
        cols: "cols",
        height: "height",
        width: "width",
      },
    },
    row: {
      parameters: {
        ref: "reference",
      },
    },
    rows: {
      parameters: {
        array: "array",
      },
    },
  },
};

export const FR_REFERENCE_FORMULA_FUNCTION_LOCALE_BUNDLE: FormulaFunctionLocaleBundle = {
  locale: "fr",
  functions: {
    address: {
      displayName: "ADRESSE",
      parameters: {
        row_num: "no_lig",
        col_num: "no_col",
        abs_num: "no_abs",
        a1: "a1",
        sheet_text: "texte_feuille",
      },
    },
    choose: {
      displayName: "CHOISIR",
      parameters: {
        index_num: "no_index",
        value1: "valeur1",
        value2: "valeur2",
      },
    },
    column: {
      displayName: "COLONNE",
      parameters: {
        ref: "reference",
      },
    },
    columns: {
      displayName: "COLONNES",
      parameters: {
        array: "matrice",
      },
    },
    formulatext: {
      displayName: "FORMULETEXTE",
      parameters: {
        ref: "reference",
      },
    },
    index: {
      parameters: {
        array: "matrice",
        row_num: "no_lig",
        column_num: "no_col",
      },
    },
    indirect: {
      parameters: {
        ref_text: "texte_ref",
        a1: "a1",
      },
    },
    lookup: {
      displayName: "RECHERCHE",
      parameters: {
        lookup_value: "valeur_cherchee",
        lookup_array: "matrice_cherchee",
        return_array: "matrice_retour",
      },
    },
    offset: {
      displayName: "DECALER",
      parameters: {
        reference: "reference",
        rows: "lignes",
        cols: "colonnes",
        height: "hauteur",
        width: "largeur",
      },
    },
    row: {
      displayName: "LIGNE",
      parameters: {
        ref: "reference",
      },
    },
    rows: {
      displayName: "LIGNES",
      parameters: {
        array: "matrice",
      },
    },
  },
};

export const REFERENCE_FORMULA_FUNCTION_LOCALE_BUNDLES: readonly FormulaFunctionLocaleBundle[] = [
  EN_REFERENCE_FORMULA_FUNCTION_LOCALE_BUNDLE,
  FR_REFERENCE_FORMULA_FUNCTION_LOCALE_BUNDLE,
];
