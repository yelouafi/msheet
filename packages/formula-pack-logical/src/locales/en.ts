import type { FormulaFunctionLocaleBundle } from "@msheet/formula/function-locale-bundle";

export const EN_LOGICAL_FORMULA_FUNCTION_LOCALE_BUNDLE: FormulaFunctionLocaleBundle = {
  locale: "en",
  functions: {
    let: {parameters: {name1: "name1", value1: "value1", calculation: "calculation"}},
    "and": {
      parameters: {
        logical1: "logical1",
        logical2: "logical2",
      },
    },
    "false": {},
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
    "ifs": {
      parameters: {
        logical_test1: "logical_test1",
        value_if_true1: "value_if_true1",
        logical_test2: "logical_test2",
        value_if_true2: "value_if_true2",
      },
    },
    "lambda": {
      parameters: {
        parameter1: "parameter1",
        calculation: "calculation",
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
    "switch": {
      parameters: {
        expression: "expression",
        value1: "value1",
        result1: "result1",
        default_or_value2: "default_or_value2",
        result2: "result2",
      },
    },
    "true": {},
    "xor": {
      parameters: {
        logical1: "logical1",
        logical2: "logical2",
      },
    },
  },
};
