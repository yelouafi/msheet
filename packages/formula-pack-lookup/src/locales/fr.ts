import type { FormulaFunctionLocaleBundle } from "@msheet/formula/function-locale-bundle";

export const FR_LOOKUP_FORMULA_FUNCTION_LOCALE_BUNDLE: FormulaFunctionLocaleBundle = {
  locale: "fr",
  functions: {
    hlookup: {
      displayName: "RECHERCHEH",
      parameters: {
        lookup_value: "valeur_cherchee",
        table_array: "table_matrice",
        row_index_num: "no_index_lig",
        range_lookup: "valeur_proche",
      },
    },
    match: {
      displayName: "EQUIV",
      parameters: {
        lookup_value: "valeur_cherchee",
        lookup_array: "matrice_cherchee",
        match_type: "type",
      },
    },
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
