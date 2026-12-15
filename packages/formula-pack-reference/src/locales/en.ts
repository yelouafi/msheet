import type { FormulaFunctionLocaleBundle } from "@msheet/formula/function-locale-bundle";

export const EN_REFERENCE_FORMULA_FUNCTION_LOCALE_BUNDLE: FormulaFunctionLocaleBundle = {
  locale: "en",
  functions: {
    areas: {
      parameters: {
        reference: "reference",
      },
    },
    hyperlink: {
      displayName: "HYPERLINK",
      description: "Creates a link to a web address or workbook location.",
      parameters: {link_location:"link_location",friendly_name:"friendly_name"},
    },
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
    getpivotdata: {
      parameters: {
        data_field: "data_field",
        pivot_table: "pivot_table",
        field: "field",
        item: "item",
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
