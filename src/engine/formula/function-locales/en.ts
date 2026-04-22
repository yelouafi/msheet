import type { FormulaFunctionLocaleBundle } from "../function-locale-bundle";

export const EN_FORMULA_FUNCTION_LOCALE_BUNDLE: FormulaFunctionLocaleBundle = {
  locale: "en",
  functions: {
    "and": {
      parameters: {
        logical1: "logical1",
        logical2: "logical2",
      },
    },
    "average": {
      parseNames: ["AVG"],
      parameters: {
        number1: "number1",
        number2: "number2",
      },
    },
    "averageif": {
      parameters: {
        range: "range",
        criteria: "criteria",
        average_range: "average_range",
      },
    },
    "averageifs": {
      parameters: {
        average_range: "average_range",
        criteria_range1: "criteria_range1",
        criteria1: "criteria1",
        criteria_range2: "criteria_range2",
        criteria2: "criteria2",
      },
    },
    "beta.inv": { parseNames: ["BETAINV"] },
    "binom.dist": { parseNames: ["BINOMDIST"] },
    "binom.inv": { parseNames: ["CRITBINOM"] },
    "ceiling_math": { parseNames: ["CEILING.MATHS"] },
    "chisq.dist.rt": { parseNames: ["CHIDIST"] },
    "chisq.inv.rt": { parseNames: ["CHIINV"] },
    "chisq.test": { parseNames: ["CHITEST"] },
    "concatenate": { parseNames: ["CONCAT"] },
    "confidence.norm": { parseNames: ["CONFIDENCE"] },
    "correl": { parseNames: ["PEARSON"] },
    "count": {
      parameters: {
        value1: "value1",
        value2: "value2",
      },
    },
    "countif": {
      parameters: {
        range: "range",
        criteria: "criteria",
      },
    },
    "countifs": {
      parameters: {
        criteria_range1: "criteria_range1",
        criteria1: "criteria1",
        criteria_range2: "criteria_range2",
        criteria2: "criteria2",
      },
    },
    "date": {
      parameters: {
        year: "year",
        month: "month",
        day: "day",
      },
    },
    "covariance_p": { parseNames: ["COVAR"] },
    "expon.dist": { parseNames: ["EXPONDIST"] },
    "f.dist.rt": { parseNames: ["FDIST"] },
    "f.inv.rt": { parseNames: ["FINV"] },
    "f.test": { parseNames: ["FTEST"] },
    "forecast": { parseNames: ["FORECAST.LINEAR"] },
    "gamma.dist": { parseNames: ["GAMMADIST"] },
    "gamma.inv": { parseNames: ["GAMMAINV"] },
    "hlookup": {
      parameters: {
        lookup_value: "lookup_value",
        table_array: "table_array",
        row_index_num: "row_index_num",
        range_lookup: "range_lookup",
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
    "index": {
      parameters: {
        array: "array",
        row_num: "row_num",
        column_num: "column_num",
      },
    },
    "lognorm.inv": { parseNames: ["LOGINV"] },
    "match": {
      parameters: {
        lookup_value: "lookup_value",
        lookup_array: "lookup_array",
        match_type: "match_type",
      },
    },
    "not": {
      parameters: {
        logical: "logical",
      },
    },
    "norm.dist": { parseNames: ["NORMDIST"] },
    "norm.inv": { parseNames: ["NORMINV"] },
    "norm.s.inv": { parseNames: ["NORMSINV"] },
    "now": { parameters: {} },
    "or": {
      parameters: {
        logical1: "logical1",
        logical2: "logical2",
      },
    },
    "PERCENTILE.INC": { parseNames: ["PERCENTILE"] },
    "PERCENTRANK.INC": { parseNames: ["PERCENTRANK"] },
    "poisson.dist": { parseNames: ["POISSON"] },
    "QUARTILE.INC": { parseNames: ["QUARTILE"] },
    "stdev_p": { parseNames: ["STDEVP"] },
    "stdev_s": { parseNames: ["STDEV"] },
    "sum": {
      parameters: {
        number1: "number1",
        number2: "number2",
      },
    },
    "sumif": {
      parameters: {
        range: "range",
        criteria: "criteria",
        sum_range: "sum_range",
      },
    },
    "sumifs": {
      parameters: {
        sum_range: "sum_range",
        criteria_range1: "criteria_range1",
        criteria1: "criteria1",
        criteria_range2: "criteria_range2",
        criteria2: "criteria2",
      },
    },
    "t.inv.2t": { parseNames: ["TINV"] },
    "t.test": { parseNames: ["TTEST"] },
    "today": { parameters: {} },
    "var_p": { parseNames: ["VARP"] },
    "var_s": { parseNames: ["VAR"] },
    "vlookup": {
      parameters: {
        lookup_value: "lookup_value",
        table_array: "table_array",
        col_index_num: "col_index_num",
        range_lookup: "range_lookup",
      },
    },
    "weibull.dist": { parseNames: ["WEIBULL"] },
    "xlookup": {
      parameters: {
        lookup_value: "lookup_value",
        lookup_array: "lookup_array",
        return_array: "return_array",
        if_not_found: "if_not_found",
        match_mode: "match_mode",
        search_mode: "search_mode",
      },
    },
    "xmatch": {
      parameters: {
        lookup_value: "lookup_value",
        lookup_array: "lookup_array",
        match_mode: "match_mode",
        search_mode: "search_mode",
      },
    },
    "z.test": { parseNames: ["ZTEST"] },
  },
};
