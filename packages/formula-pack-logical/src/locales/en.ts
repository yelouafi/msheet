import type { FormulaFunctionLocaleBundle } from "@msheet/formula/function-locale-bundle";

export const EN_LOGICAL_FORMULA_FUNCTION_LOCALE_BUNDLE: FormulaFunctionLocaleBundle = {
  locale: "en",
  functions: {
    "and": {
      parameters: {
        logical1: "logical1",
        logical2: "logical2",
      },
    },
    "if": {
      parameters: {
        logical_test: "logical_test",
        value_if_true: "value_if_true",
        value_if_false: "value_if_false",
      },
    },
    "iferror": {
      parameters: {
        value: "value",
        value_if_error: "value_if_error",
      },
    },
    "ifna": {
      parameters: {
        value: "value",
        value_if_na: "value_if_na",
      },
    },
    "not": {
      parameters: {
        logical: "logical",
      },
    },
    "or": {
      parameters: {
        logical1: "logical1",
        logical2: "logical2",
      },
    },
  },
};
