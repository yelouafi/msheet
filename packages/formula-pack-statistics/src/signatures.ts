import type { FormulaFunctionSignature } from "@msheet/formula/function-definition";
import {
  allowOmittedArguments,
  buildFunctionSignatures,
  opt,
  req,
  sig,
} from "@msheet/formula/function-signature-synthesis";
import { STATISTICS_FUNCTIONS } from "./functions";

const repeatNumbers = sig([req("number1"), opt("number2")], 1);
const repeatValues = sig([req("value1"), opt("value2")], 1);
const pairedArrays = sig([req("array1"), req("array2")]);
const knownYKnownX = sig([req("known_y"), req("known_x")]);

const EXPLICIT_STATISTICS_FORMULA_FUNCTION_SIGNATURES: Readonly<
  Record<string, FormulaFunctionSignature>
> = {
  avedev: repeatNumbers,
  correl: pairedArrays,
  covariance_p: pairedArrays,
  covariance_s: pairedArrays,
  devsq: repeatNumbers,
  forecast: sig([req("x"), req("known_y"), req("known_x")]),
  "forecast.ets": allowOmittedArguments(sig([
    req("target_date"),
    req("values"),
    req("timeline"),
    opt("seasonality"),
    opt("data_completion"),
    opt("aggregation"),
  ])),
  "forecast.ets.confint": allowOmittedArguments(sig([
    req("target_date"),
    req("values"),
    req("timeline"),
    opt("confidence_level"),
    opt("seasonality"),
    opt("data_completion"),
    opt("aggregation"),
  ])),
  "forecast.ets.seasonality": allowOmittedArguments(sig([
    req("values"),
    req("timeline"),
    opt("data_completion"),
    opt("aggregation"),
  ])),
  "forecast.ets.stat": allowOmittedArguments(sig([
    req("values"),
    req("timeline"),
    req("statistic_type"),
    opt("seasonality"),
    opt("data_completion"),
    opt("aggregation"),
  ])),
  geomean: repeatNumbers,
  growth: allowOmittedArguments(sig([
    req("known_y"),
    opt("known_x"),
    opt("new_x"),
    opt("const"),
  ])),
  harmean: repeatNumbers,
  intercept: knownYKnownX,
  kurt: repeatNumbers,
  linest: allowOmittedArguments(sig([
    req("known_y"),
    opt("known_x"),
    opt("const"),
    opt("stats"),
  ])),
  logest: allowOmittedArguments(sig([
    req("known_y"),
    opt("known_x"),
    opt("const"),
    opt("stats"),
  ])),
  "mode.mult": repeatNumbers,
  "PERCENTILE.EXC": sig([req("array"), req("k")]),
  "PERCENTILE.INC": sig([req("array"), req("k")]),
  "PERCENTRANK.EXC": sig([req("array"), req("x"), opt("significance")]),
  "PERCENTRANK.INC": sig([req("array"), req("x"), opt("significance")]),
  "QUARTILE.EXC": sig([req("array"), req("quart")]),
  "QUARTILE.INC": sig([req("array"), req("quart")]),
  rsq: knownYKnownX,
  skew: repeatNumbers,
  "skew.p": repeatNumbers,
  slope: knownYKnownX,
  standardize: sig([req("x"), req("mean"), req("standard_dev")]),
  stdev_p: repeatNumbers,
  stdev_s: repeatNumbers,
  stdeva: repeatValues,
  stdevpa: repeatValues,
  steyx: knownYKnownX,
  trend: allowOmittedArguments(sig([
    req("known_y"),
    opt("known_x"),
    opt("new_x"),
    opt("const"),
  ])),
  trimmean: sig([req("array"), req("percent")]),
  var_p: repeatNumbers,
  var_s: repeatNumbers,
  vara: repeatValues,
  varpa: repeatValues,
};

const GENERATED_STATISTICS_FORMULA_FUNCTION_SIGNATURES = buildFunctionSignatures(
  STATISTICS_FUNCTIONS,
  EXPLICIT_STATISTICS_FORMULA_FUNCTION_SIGNATURES,
);

const FALLBACK_STATISTICS_FORMULA_FUNCTION_SIGNATURE = repeatValues;

export const STATISTICS_FORMULA_FUNCTION_SIGNATURES: Readonly<
  Record<string, FormulaFunctionSignature>
> = Object.fromEntries(
  STATISTICS_FUNCTIONS.map((definition) => [
    definition.id,
    GENERATED_STATISTICS_FORMULA_FUNCTION_SIGNATURES[definition.id]
      ?? FALLBACK_STATISTICS_FORMULA_FUNCTION_SIGNATURE,
  ]),
);
