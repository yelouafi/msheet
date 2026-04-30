import type { FormulaFunctionLocaleBundle } from "@msheet/formula/function-locale-bundle";

export const EN_AGGREGATES_FORMULA_FUNCTION_LOCALE_BUNDLE: FormulaFunctionLocaleBundle = {
  locale: "en",
  functions: {
    average: {
      parseNames: ["AVG"],
      parameters: {
        number1: "number1",
        number2: "number2",
      },
    },
    averageif: {
      parameters: {
        range: "range",
        criteria: "criteria",
        average_range: "average_range",
      },
    },
    averageifs: {
      parameters: {
        average_range: "average_range",
        criteria_range1: "criteria_range1",
        criteria1: "criteria1",
        criteria_range2: "criteria_range2",
        criteria2: "criteria2",
      },
    },
    count: {
      parameters: {
        value1: "value1",
        value2: "value2",
      },
    },
    countif: {
      parameters: {
        range: "range",
        criteria: "criteria",
      },
    },
    countifs: {
      parameters: {
        criteria_range1: "criteria_range1",
        criteria1: "criteria1",
        criteria_range2: "criteria_range2",
        criteria2: "criteria2",
      },
    },
    sum: {
      parameters: {
        number1: "number1",
        number2: "number2",
      },
    },
    sumif: {
      parameters: {
        range: "range",
        criteria: "criteria",
        sum_range: "sum_range",
      },
    },
    sumifs: {
      parameters: {
        sum_range: "sum_range",
        criteria_range1: "criteria_range1",
        criteria1: "criteria1",
        criteria_range2: "criteria_range2",
        criteria2: "criteria2",
      },
    },
  },
};
