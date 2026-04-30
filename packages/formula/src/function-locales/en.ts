import type { FormulaFunctionLocaleBundle } from "../function-locale-bundle";

export const EN_FORMULA_FUNCTION_LOCALE_BUNDLE: FormulaFunctionLocaleBundle = {
  locale: "en",
  functions: {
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
    "lognorm.inv": { parseNames: ["LOGINV"] },
    "norm.dist": { parseNames: ["NORMDIST"] },
    "norm.inv": { parseNames: ["NORMINV"] },
    "norm.s.inv": { parseNames: ["NORMSINV"] },
    "now": { parameters: {} },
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
    "weibull.dist": { parseNames: ["WEIBULL"] },
    "z.test": { parseNames: ["ZTEST"] },
  },
};
