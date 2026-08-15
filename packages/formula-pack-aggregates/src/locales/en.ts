import type { FormulaFunctionLocaleBundle } from "@msheet/formula/function-locale-bundle";

export const EN_AGGREGATES_FORMULA_FUNCTION_LOCALE_BUNDLE: FormulaFunctionLocaleBundle = {
  locale: "en",
  functions: {
    aggregate: {
      parameters: {
        function_num: "function_num",
        options: "options",
        ref1: "ref1",
        ref2: "ref2",
      },
    },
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
    averagea: {
      parameters: {
        value1: "value1",
        value2: "value2",
      },
    },
    count: {
      parameters: {
        value1: "value1",
        value2: "value2",
      },
    },
    counta: {
      parameters: {
        value1: "value1",
        value2: "value2",
      },
    },
    countblank: {
      parameters: {
        range: "range",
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
    large: {
      parameters: {
        array: "array",
        k: "k",
      },
    },
    max: {
      parameters: {
        number1: "number1",
        number2: "number2",
      },
    },
    maxa: {
      parameters: {
        value1: "value1",
        value2: "value2",
      },
    },
    maxifs: {
      parameters: {
        max_range: "max_range",
        criteria_range1: "criteria_range1",
        criteria1: "criteria1",
        criteria_range2: "criteria_range2",
        criteria2: "criteria2",
      },
    },
    median: {
      parameters: {
        number1: "number1",
        number2: "number2",
      },
    },
    min: {
      parameters: {
        number1: "number1",
        number2: "number2",
      },
    },
    mina: {
      parameters: {
        value1: "value1",
        value2: "value2",
      },
    },
    minifs: {
      parameters: {
        min_range: "min_range",
        criteria_range1: "criteria_range1",
        criteria1: "criteria1",
        criteria_range2: "criteria_range2",
        criteria2: "criteria2",
      },
    },
    mode: {
      parameters: {
        number1: "number1",
        number2: "number2",
      },
    },
    "mode.sngl": {
      parameters: {
        number1: "number1",
        number2: "number2",
      },
    },
    percentof: {
      parameters: {
        subset: "subset",
        total: "total",
      },
    },
    product: {
      parameters: {
        number1: "number1",
        number2: "number2",
      },
    },
    rank: {
      parameters: {
        number: "number",
        ref: "ref",
        order: "order",
      },
    },
    "rank.avg": {
      parameters: {
        number: "number",
        ref: "ref",
        order: "order",
      },
    },
    "rank.eq": {
      parameters: {
        number: "number",
        ref: "ref",
        order: "order",
      },
    },
    small: {
      parameters: {
        array: "array",
        k: "k",
      },
    },
    subtotal: {
      parameters: {
        function_num: "function_num",
        ref1: "ref1",
        ref2: "ref2",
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
    sumproduct: {
      parameters: {
        array1: "array1",
        array2: "array2",
      },
    },
  },
};
