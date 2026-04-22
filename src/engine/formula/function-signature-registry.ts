import type {
  FormulaFunctionSignature,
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

const FUNCTION_SIGNATURES_BY_ID: Readonly<Record<string, FormulaFunctionSignature>> = {
  and: signature([required("logical1"), optional("logical2")], 1),
  average: signature([required("number1"), optional("number2")], 1),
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
  hlookup: signature([
    required("lookup_value"),
    required("table_array"),
    required("row_index_num"),
    optional("range_lookup"),
  ]),
  if: signature([required("logical_test"), required("value_if_true"), optional("value_if_false")]),
  iferror: signature([required("value"), required("value_if_error")]),
  ifna: signature([required("value"), required("value_if_na")]),
  index: signature([required("array"), required("row_num"), optional("column_num")]),
  match: signature([required("lookup_value"), required("lookup_array"), optional("match_type")]),
  not: signature([required("logical")]),
  now: signature([]),
  or: signature([required("logical1"), optional("logical2")], 1),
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
  today: signature([]),
  vlookup: signature([
    required("lookup_value"),
    required("table_array"),
    required("col_index_num"),
    optional("range_lookup"),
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
};

export function getCoreFunctionSignature(
  functionId: string,
): FormulaFunctionSignature | null {
  return FUNCTION_SIGNATURES_BY_ID[functionId] ?? null;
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
