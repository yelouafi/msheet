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
