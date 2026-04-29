import type {
  FormulaFunctionSignature,
  FormulaFunctionSignatureParameterOption,
  FormulaFunctionSignatureParameter,
} from "./function-definition";

function required(id: string): FormulaFunctionSignatureParameter {
  return { id };
}

function optional(id: string): FormulaFunctionSignatureParameter {
  return { id, optional: true };
}

function signature(
  parameters: readonly FormulaFunctionSignatureParameter[],
  repeatableParameterStart?: number,
): FormulaFunctionSignature {
  return repeatableParameterStart === undefined
    ? { parameters }
    : { parameters, repeatableParameterStart };
}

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
  address: signature([
    required("row_num"),
    required("col_num"),
    optional("abs_num"),
    optional("a1"),
    optional("sheet_text"),
  ]),
  aggregate: signature([
    { id: "function_num", options: AGGREGATE_FUNCTION_OPTIONS },
    required("options"),
    required("ref1"),
    optional("ref2"),
  ], 3),
  and: signature([required("logical1"), optional("logical2")], 1),
  average: signature([required("number1"), optional("number2")], 1),
  averagea: signature([required("value1"), optional("value2")], 1),
  averageif: signature([required("range"), required("criteria"), optional("average_range")]),
  averageifs: signature(
    [
      required("average_range"),
      required("criteria_range1"),
      required("criteria1"),
      optional("criteria_range2"),
      optional("criteria2"),
    ],
    3,
  ),
  count: signature([required("value1"), optional("value2")], 1),
  counta: signature([required("value1"), optional("value2")], 1),
  countblank: signature([required("range")]),
  countif: signature([required("range"), required("criteria")]),
  countifs: signature(
    [
      required("criteria_range1"),
      required("criteria1"),
      optional("criteria_range2"),
      optional("criteria2"),
    ],
    2,
  ),
  date: signature([required("year"), required("month"), required("day")]),
  datevalue: signature([required("date_text")]),
  day: signature([required("serial_number")]),
  datedif: signature([required("start_date"), required("end_date"), required("unit")]),
  days: signature([required("end_date"), required("start_date")]),
  days360: signature([required("start_date"), required("end_date"), optional("method")]),
  decimal: signature([required("text"), required("radix")]),
  edate: signature([required("start_date"), required("months")]),
  eomonth: signature([required("start_date"), required("months")]),
  exact: signature([required("text1"), required("text2")]),
  false: signature([]),
  find: signature([required("find_text"), required("within_text"), optional("start_num")]),
  hlookup: signature([
    required("lookup_value"),
    required("table_array"),
    required("row_index_num"),
    optional("range_lookup"),
  ]),
  hour: signature([required("serial_number")]),
  if: signature([required("logical_test"), required("value_if_true"), optional("value_if_false")]),
  ifs: signature(
    [
      required("logical_test1"),
      required("value_if_true1"),
      optional("logical_test2"),
      optional("value_if_true2"),
    ],
    2,
  ),
  iferror: signature([required("value"), required("value_if_error")]),
  ifna: signature([required("value"), required("value_if_na")]),
  index: signature([required("array"), required("row_num"), optional("column_num")]),
  large: signature([required("array"), required("k")]),
  minute: signature([required("serial_number")]),
  match: signature([required("lookup_value"), required("lookup_array"), optional("match_type")]),
  max: signature([required("number1"), optional("number2")], 1),
  maxa: signature([required("value1"), optional("value2")], 1),
  maxifs: signature(
    [
      required("max_range"),
      required("criteria_range1"),
      required("criteria1"),
      optional("criteria_range2"),
      optional("criteria2"),
    ],
    3,
  ),
  median: signature([required("number1"), optional("number2")], 1),
  min: signature([required("number1"), optional("number2")], 1),
  mina: signature([required("value1"), optional("value2")], 1),
  minifs: signature(
    [
      required("min_range"),
      required("criteria_range1"),
      required("criteria1"),
      optional("criteria_range2"),
      optional("criteria2"),
    ],
    3,
  ),
  mode: signature([required("number1"), optional("number2")], 1),
  "mode.sngl": signature([required("number1"), optional("number2")], 1),
  n: signature([required("value")]),
  na: signature([]),
  networkdays: signature([required("start_date"), required("end_date"), optional("holidays")]),
  "networkdays_intl": signature([
    required("start_date"),
    required("end_date"),
    optional("weekend"),
    optional("holidays"),
  ]),
  numbervalue: signature([
    required("text"),
    optional("decimal_separator"),
    optional("group_separator"),
  ]),
  not: signature([required("logical")]),
  now: signature([]),
  or: signature([required("logical1"), optional("logical2")], 1),
  percentof: signature([required("subset"), required("total")]),
  product: signature([required("number1"), optional("number2")], 1),
  replace: signature([
    required("old_text"),
    required("start_num"),
    required("num_chars"),
    required("new_text"),
  ]),
  rank: signature([required("number"), required("ref"), optional("order")]),
  "rank.avg": signature([required("number"), required("ref"), optional("order")]),
  "rank.eq": signature([required("number"), required("ref"), optional("order")]),
  search: signature([required("find_text"), required("within_text"), optional("start_num")]),
  second: signature([required("serial_number")]),
  small: signature([required("array"), required("k")]),
  subtotal: signature([
    { id: "function_num", options: SUBTOTAL_FUNCTION_OPTIONS },
    required("ref1"),
    optional("ref2"),
  ], 2),
  sum: signature([required("number1"), optional("number2")], 1),
  sumif: signature([required("range"), required("criteria"), optional("sum_range")]),
  sumifs: signature(
    [
      required("sum_range"),
      required("criteria_range1"),
      required("criteria1"),
      optional("criteria_range2"),
      optional("criteria2"),
    ],
    3,
  ),
  sumproduct: signature([required("array1"), optional("array2")], 1),
  time: signature([required("hour"), required("minute"), required("second")]),
  timevalue: signature([required("time_text")]),
  today: signature([]),
  true: signature([]),
  value: signature([required("text")]),
  vlookup: signature([
    required("lookup_value"),
    required("table_array"),
    required("col_index_num"),
    optional("range_lookup"),
  ]),
  weekday: signature([required("serial_number"), optional("return_type")]),
  weeknum: signature([required("serial_number"), optional("return_type")]),
  workday: signature([required("start_date"), required("days"), optional("holidays")]),
  "workday_intl": signature([
    required("start_date"),
    required("days"),
    optional("weekend"),
    optional("holidays"),
  ]),
  xlookup: signature([
    required("lookup_value"),
    required("lookup_array"),
    required("return_array"),
    optional("if_not_found"),
    optional("match_mode"),
    optional("search_mode"),
  ]),
  xmatch: signature([
    required("lookup_value"),
    required("lookup_array"),
    optional("match_mode"),
    optional("search_mode"),
  ]),
  xor: signature([required("logical1"), optional("logical2")], 1),
  year: signature([required("serial_number")]),
  yearfrac: signature([required("start_date"), required("end_date"), optional("basis")]),
  isoweeknum: signature([required("date")]),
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
