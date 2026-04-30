import type { FormulaFunctionLocaleBundle } from "@msheet/formula/function-locale-bundle";

export const EN_ARRAY_REDUCERS_FORMULA_FUNCTION_LOCALE_BUNDLE: FormulaFunctionLocaleBundle = {
  locale: "en",
  functions: {
    array_constrain: {
      parameters: {
        input_range: "input_range",
        num_rows: "num_rows",
        num_cols: "num_cols",
      },
    },
    flatten: {
      parameters: {
        range1: "range1",
        range2: "range2",
      },
    },
    frequency: {
      parameters: {
        data_array: "data_array",
        bins_array: "bins_array",
      },
    },
    sumx2my2: {
      parameters: {
        array_x: "array_x",
        array_y: "array_y",
      },
    },
    sumx2py2: {
      parameters: {
        array_x: "array_x",
        array_y: "array_y",
      },
    },
    sumxmy2: {
      parameters: {
        array_x: "array_x",
        array_y: "array_y",
      },
    },
  },
};
