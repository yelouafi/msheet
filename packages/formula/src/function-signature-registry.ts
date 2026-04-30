import type {
  FormulaFunctionSignature,
  FormulaFunctionSignatureParameter,
  FormulaFunctionSignatureParameterOption,
} from "./function-definition";
import { opt, req, sig } from "./function-signature-synthesis";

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

export const CORE_FUNCTION_SIGNATURES_BY_ID: Readonly<Record<string, FormulaFunctionSignature>> = {
  aggregate: sig([
    { id: "function_num", options: AGGREGATE_FUNCTION_OPTIONS },
    req("options"),
    req("ref1"),
    opt("ref2"),
  ], 3),
  and: sig([req("logical1"), opt("logical2")], 1),
  average: sig([req("number1"), opt("number2")], 1),
  averagea: sig([req("value1"), opt("value2")], 1),
  averageif: sig([req("range"), req("criteria"), opt("average_range")]),
  averageifs: sig(
    [
      req("average_range"),
      req("criteria_range1"),
      req("criteria1"),
      opt("criteria_range2"),
      opt("criteria2"),
    ],
    3,
  ),
  count: sig([req("value1"), opt("value2")], 1),
  counta: sig([req("value1"), opt("value2")], 1),
  countblank: sig([req("range")]),
  countif: sig([req("range"), req("criteria")]),
  countifs: sig(
    [
      req("criteria_range1"),
      req("criteria1"),
      opt("criteria_range2"),
      opt("criteria2"),
    ],
    2,
  ),
  date: sig([req("year"), req("month"), req("day")]),
  datevalue: sig([req("date_text")]),
  day: sig([req("serial_number")]),
  datedif: sig([req("start_date"), req("end_date"), req("unit")]),
  days: sig([req("end_date"), req("start_date")]),
  days360: sig([req("start_date"), req("end_date"), opt("method")]),
  decimal: sig([req("text"), req("radix")]),
  edate: sig([req("start_date"), req("months")]),
  eomonth: sig([req("start_date"), req("months")]),
  exact: sig([req("text1"), req("text2")]),
  false: sig([]),
  find: sig([req("find_text"), req("within_text"), opt("start_num")]),
  hour: sig([req("serial_number")]),
  if: sig([req("logical_test"), req("value_if_true"), opt("value_if_false")]),
  ifs: sig(
    [
      req("logical_test1"),
      req("value_if_true1"),
      opt("logical_test2"),
      opt("value_if_true2"),
    ],
    2,
  ),
  iferror: sig([req("value"), req("value_if_error")]),
  ifna: sig([req("value"), req("value_if_na")]),
  large: sig([req("array"), req("k")]),
  minute: sig([req("serial_number")]),
  max: sig([req("number1"), opt("number2")], 1),
  maxa: sig([req("value1"), opt("value2")], 1),
  maxifs: sig(
    [
      req("max_range"),
      req("criteria_range1"),
      req("criteria1"),
      opt("criteria_range2"),
      opt("criteria2"),
    ],
    3,
  ),
  median: sig([req("number1"), opt("number2")], 1),
  min: sig([req("number1"), opt("number2")], 1),
  mina: sig([req("value1"), opt("value2")], 1),
  minifs: sig(
    [
      req("min_range"),
      req("criteria_range1"),
      req("criteria1"),
      opt("criteria_range2"),
      opt("criteria2"),
    ],
    3,
  ),
  mode: sig([req("number1"), opt("number2")], 1),
  "mode.sngl": sig([req("number1"), opt("number2")], 1),
  n: sig([req("value")]),
  na: sig([]),
  networkdays: sig([req("start_date"), req("end_date"), opt("holidays")]),
  "networkdays_intl": sig([
    req("start_date"),
    req("end_date"),
    opt("weekend"),
    opt("holidays"),
  ]),
  numbervalue: sig([
    req("text"),
    opt("decimal_separator"),
    opt("group_separator"),
  ]),
  not: sig([req("logical")]),
  now: sig([]),
  or: sig([req("logical1"), opt("logical2")], 1),
  percentof: sig([req("subset"), req("total")]),
  product: sig([req("number1"), opt("number2")], 1),
  replace: sig([
    req("old_text"),
    req("start_num"),
    req("num_chars"),
    req("new_text"),
  ]),
  rank: sig([req("number"), req("ref"), opt("order")]),
  "rank.avg": sig([req("number"), req("ref"), opt("order")]),
  "rank.eq": sig([req("number"), req("ref"), opt("order")]),
  search: sig([req("find_text"), req("within_text"), opt("start_num")]),
  second: sig([req("serial_number")]),
  small: sig([req("array"), req("k")]),
  subtotal: sig([
    { id: "function_num", options: SUBTOTAL_FUNCTION_OPTIONS },
    req("ref1"),
    opt("ref2"),
  ], 2),
  sum: sig([req("number1"), opt("number2")], 1),
  sumif: sig([req("range"), req("criteria"), opt("sum_range")]),
  sumifs: sig(
    [
      req("sum_range"),
      req("criteria_range1"),
      req("criteria1"),
      opt("criteria_range2"),
      opt("criteria2"),
    ],
    3,
  ),
  sumproduct: sig([req("array1"), opt("array2")], 1),
  time: sig([req("hour"), req("minute"), req("second")]),
  timevalue: sig([req("time_text")]),
  today: sig([]),
  true: sig([]),
  value: sig([req("text")]),
  weekday: sig([req("serial_number"), opt("return_type")]),
  weeknum: sig([req("serial_number"), opt("return_type")]),
  workday: sig([req("start_date"), req("days"), opt("holidays")]),
  "workday_intl": sig([
    req("start_date"),
    req("days"),
    opt("weekend"),
    opt("holidays"),
  ]),
  xor: sig([req("logical1"), opt("logical2")], 1),
  year: sig([req("serial_number")]),
  yearfrac: sig([req("start_date"), req("end_date"), opt("basis")]),
  isoweeknum: sig([req("date")]),
};

export function getCoreFunctionSignature(
  functionId: string,
): FormulaFunctionSignature | null {
  return CORE_FUNCTION_SIGNATURES_BY_ID[functionId] ?? null;
}

export function resolveFunctionSignatureParameterIndex(
  signatureDefinition: FormulaFunctionSignature,
  argumentIndex: number,
): number | null {
  if (argumentIndex < 0) return null;
  if (argumentIndex < signatureDefinition.parameters.length) {
    return argumentIndex;
  }

  const repeatableStart = signatureDefinition.repeatableParameterStart;
  if (
    repeatableStart === undefined
    || repeatableStart < 0
    || repeatableStart >= signatureDefinition.parameters.length
  ) {
    return null;
  }

  const repeatableBlockLength = signatureDefinition.parameters.length - repeatableStart;
  if (repeatableBlockLength <= 0) return null;

  return repeatableStart + ((argumentIndex - repeatableStart) % repeatableBlockLength);
}

export function resolveFunctionSignatureParameter(
  signatureDefinition: FormulaFunctionSignature,
  argumentIndex: number,
): FormulaFunctionSignatureParameter | null {
  const parameterIndex = resolveFunctionSignatureParameterIndex(signatureDefinition, argumentIndex);
  return parameterIndex === null
    ? null
    : signatureDefinition.parameters[parameterIndex] ?? null;
}
