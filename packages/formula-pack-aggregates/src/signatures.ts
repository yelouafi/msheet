import type {
  FormulaFunctionSignature,
  FormulaFunctionSignatureParameterOption,
} from "@msheet/formula/function-definition";
import {
  allowOmittedArguments,
  buildFunctionSignatures,
  opt,
  req,
  sig,
} from "@msheet/formula/function-signature-synthesis";
import { AGGREGATE_FUNCTIONS } from "./aggregates";

function option(
  value: string,
  config: Omit<FormulaFunctionSignatureParameterOption, "value"> = {},
): FormulaFunctionSignatureParameterOption {
  return { value, ...config };
}

function functionOption(
  value: string,
  functionId: string,
  annotation?: FormulaFunctionSignatureParameterOption["annotation"],
): FormulaFunctionSignatureParameterOption {
  return option(value, { functionId, annotation });
}

const SUBTOTAL_FUNCTION_OPTIONS: readonly FormulaFunctionSignatureParameterOption[] = [
  functionOption("1", "average"),
  functionOption("2", "count"),
  functionOption("3", "counta"),
  functionOption("4", "max"),
  functionOption("5", "min"),
  functionOption("6", "product"),
  functionOption("7", "stdev_s"),
  functionOption("8", "stdev_p"),
  functionOption("9", "sum"),
  functionOption("10", "var_s"),
  functionOption("11", "var_p"),
  functionOption("101", "average", "ignore_hidden_rows"),
  functionOption("102", "count", "ignore_hidden_rows"),
  functionOption("103", "counta", "ignore_hidden_rows"),
  functionOption("104", "max", "ignore_hidden_rows"),
  functionOption("105", "min", "ignore_hidden_rows"),
  functionOption("106", "product", "ignore_hidden_rows"),
  functionOption("107", "stdev_s", "ignore_hidden_rows"),
  functionOption("108", "stdev_p", "ignore_hidden_rows"),
  functionOption("109", "sum", "ignore_hidden_rows"),
  functionOption("110", "var_s", "ignore_hidden_rows"),
  functionOption("111", "var_p", "ignore_hidden_rows"),
];

const AGGREGATE_FUNCTION_OPTIONS: readonly FormulaFunctionSignatureParameterOption[] = [
  functionOption("1", "average"),
  functionOption("2", "count"),
  functionOption("3", "counta"),
  functionOption("4", "max"),
  functionOption("5", "min"),
  functionOption("6", "product"),
  functionOption("7", "stdev_s"),
  functionOption("8", "stdev_p"),
  functionOption("9", "sum"),
  functionOption("10", "var_s"),
  functionOption("11", "var_p"),
  functionOption("12", "median"),
  functionOption("13", "mode.sngl"),
  functionOption("14", "large"),
  functionOption("15", "small"),
  functionOption("16", "PERCENTILE.INC"),
  functionOption("17", "QUARTILE.INC"),
  option("18", { label: "PERCENTILE.EXC" }),
  option("19", { label: "QUARTILE.EXC" }),
];

const EXPLICIT_AGGREGATES_FORMULA_FUNCTION_SIGNATURES: Readonly<
  Record<string, FormulaFunctionSignature>
> = {
  aggregate: sig([
    { id: "function_num", options: AGGREGATE_FUNCTION_OPTIONS },
    req("options"),
    req("ref1"),
    opt("ref2"),
  ], 3),
  average: sig([req("number1"), opt("number2")], 1),
  averagea: sig([req("value1"), opt("value2")], 1),
  averageif: sig([req("range"), req("criteria"), opt("average_range")]),
  averageifs: allowOmittedArguments(sig(
    [
      req("average_range"),
      req("criteria_range1"),
      req("criteria1"),
      opt("criteria_range2"),
      opt("criteria2"),
    ],
    3,
  )),
  count: sig([req("value1"), opt("value2")], 1),
  counta: sig([req("value1"), opt("value2")], 1),
  countblank: sig([req("range")]),
  countif: sig([req("range"), req("criteria")]),
  countifs: allowOmittedArguments(sig(
    [
      req("criteria_range1"),
      req("criteria1"),
      opt("criteria_range2"),
      opt("criteria2"),
    ],
    2,
  )),
  large: sig([req("array"), req("k")]),
  max: sig([req("number1"), opt("number2")], 1),
  maxa: sig([req("value1"), opt("value2")], 1),
  maxifs: allowOmittedArguments(sig(
    [
      req("max_range"),
      req("criteria_range1"),
      req("criteria1"),
      opt("criteria_range2"),
      opt("criteria2"),
    ],
    3,
  )),
  median: sig([req("number1"), opt("number2")], 1),
  min: sig([req("number1"), opt("number2")], 1),
  mina: sig([req("value1"), opt("value2")], 1),
  minifs: allowOmittedArguments(sig(
    [
      req("min_range"),
      req("criteria_range1"),
      req("criteria1"),
      opt("criteria_range2"),
      opt("criteria2"),
    ],
    3,
  )),
  mode: sig([req("number1"), opt("number2")], 1),
  "mode.sngl": sig([req("number1"), opt("number2")], 1),
  percentof: sig([req("subset"), req("total")]),
  product: sig([req("number1"), opt("number2")], 1),
  rank: sig([req("number"), req("ref"), opt("order")]),
  "rank.avg": sig([req("number"), req("ref"), opt("order")]),
  "rank.eq": sig([req("number"), req("ref"), opt("order")]),
  small: sig([req("array"), req("k")]),
  subtotal: sig([
    { id: "function_num", options: SUBTOTAL_FUNCTION_OPTIONS },
    req("ref1"),
    opt("ref2"),
  ], 2),
  sum: sig([req("number1"), opt("number2")], 1),
  sumif: sig([req("range"), req("criteria"), opt("sum_range")]),
  sumifs: allowOmittedArguments(sig(
    [
      req("sum_range"),
      req("criteria_range1"),
      req("criteria1"),
      opt("criteria_range2"),
      opt("criteria2"),
    ],
    3,
  )),
  sumproduct: sig([req("array1"), opt("array2")], 1),
};

export const AGGREGATES_FORMULA_FUNCTION_SIGNATURES = buildFunctionSignatures(
  AGGREGATE_FUNCTIONS,
  EXPLICIT_AGGREGATES_FORMULA_FUNCTION_SIGNATURES,
);
