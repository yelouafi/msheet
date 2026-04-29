import type { FormulaFunctionLocaleBundle } from "@msheet/formula/function-locale-bundle";

export const EN_LOOKUP_FORMULA_FUNCTION_LOCALE_BUNDLE: FormulaFunctionLocaleBundle = {
  locale: "en",
  functions: {
    hlookup: {
      parameters: {
        lookup_value: "lookup_value",
        table_array: "table_array",
        row_index_num: "row_index_num",
        range_lookup: "range_lookup",
      },
    },
    index: {
      parameters: {
        array: "array",
        row_num: "row_num",
        column_num: "column_num",
      },
    },
    match: {
      parameters: {
        lookup_value: "lookup_value",
        lookup_array: "lookup_array",
        match_type: "match_type",
      },
    },
    vlookup: {
      parameters: {
        lookup_value: "lookup_value",
        table_array: "table_array",
        col_index_num: "col_index_num",
        range_lookup: "range_lookup",
      },
    },
    xlookup: {
      parameters: {
        lookup_value: "lookup_value",
        lookup_array: "lookup_array",
        return_array: "return_array",
        if_not_found: "if_not_found",
        match_mode: "match_mode",
        search_mode: "search_mode",
      },
    },
    xmatch: {
      parameters: {
        lookup_value: "lookup_value",
        lookup_array: "lookup_array",
        match_mode: "match_mode",
        search_mode: "search_mode",
      },
    },
  },
};

export const FR_LOOKUP_FORMULA_FUNCTION_LOCALE_BUNDLE: FormulaFunctionLocaleBundle = {
  locale: "fr",
  functions: {
    address: { displayName: "ADRESSE" },
    choose: { displayName: "CHOISIR" },
    column: { displayName: "COLONNE" },
    columns: { displayName: "COLONNES" },
    formulatext: { displayName: "FORMULETEXTE" },
    hlookup: {
      displayName: "RECHERCHEH",
      parameters: {
        lookup_value: "valeur_cherchee",
        table_array: "table_matrice",
        row_index_num: "no_index_lig",
        range_lookup: "valeur_proche",
      },
    },
    index: {
      parameters: {
        array: "matrice",
        row_num: "no_lig",
        column_num: "no_col",
      },
    },
    lookup: { displayName: "RECHERCHE" },
    match: {
      displayName: "EQUIV",
      parameters: {
        lookup_value: "valeur_cherchee",
        lookup_array: "matrice_cherchee",
        match_type: "type",
      },
    },
    offset: { displayName: "DECALER" },
    row: { displayName: "LIGNE" },
    rows: { displayName: "LIGNES" },
    vlookup: {
      displayName: "RECHERCHEV",
      parameters: {
        lookup_value: "valeur_cherchee",
        table_array: "table_matrice",
        col_index_num: "no_index_col",
        range_lookup: "valeur_proche",
      },
    },
    xlookup: {
      displayName: "RECHERCHEX",
      parameters: {
        lookup_value: "valeur_cherchee",
        lookup_array: "matrice_cherchee",
        return_array: "matrice_retour",
        if_not_found: "si_non_trouve",
        match_mode: "mode_correspondance",
        search_mode: "mode_recherche",
      },
    },
    xmatch: {
      displayName: "EQUIVX",
      parameters: {
        lookup_value: "valeur_cherchee",
        lookup_array: "matrice_cherchee",
        match_mode: "mode_correspondance",
        search_mode: "mode_recherche",
      },
    },
  },
};

export const LOOKUP_FORMULA_FUNCTION_LOCALE_BUNDLES: readonly FormulaFunctionLocaleBundle[] = [
  EN_LOOKUP_FORMULA_FUNCTION_LOCALE_BUNDLE,
  FR_LOOKUP_FORMULA_FUNCTION_LOCALE_BUNDLE,
];
