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
