import type { FormulaFunctionSignature, FormulaFunctionSignatureParameter } from "@msheet/formula/function-definition";
import { buildFormulaFunctionSignaturesFromDefinitions } from "@msheet/formula/function-signature-synthesis";
import { ARRAY_FUNCTIONS } from "./array";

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

export const ARRAY_FORMULA_FUNCTION_SIGNATURES: Readonly<Record<string, FormulaFunctionSignature>> = {
  randarray: signature([
    optional("rows"),
    optional("columns"),
    optional("min"),
    optional("max"),
    optional("whole_number"),
  ]),
  sequence: signature([
    required("rows"),
    optional("columns"),
    optional("start"),
    optional("step"),
  ]),
  expand: signature([
    required("array"),
    required("rows"),
    optional("columns"),
    optional("pad_with"),
  ]),
  transpose: signature([required("array")]),
  tocol: signature([required("array"), optional("ignore"), optional("scan_by_column")]),
  torow: signature([required("array"), optional("ignore"), optional("scan_by_column")]),
  wraprows: signature([required("vector"), required("wrap_count"), optional("pad_with")]),
  wrapcols: signature([required("vector"), required("wrap_count"), optional("pad_with")]),
  makearray: signature([required("rows"), required("columns"), required("lambda")]),
  byrow: signature([required("array"), required("lambda")]),
  bycol: signature([required("array"), required("lambda")]),
  reduce: signature([required("initial_value"), required("array"), required("lambda")]),
  scan: signature([required("initial_value"), required("array"), required("lambda")]),
  hstack: signature([required("array1"), optional("array2")], 1),
  vstack: signature([required("array1"), optional("array2")], 1),
  take: signature([required("array"), required("rows"), optional("columns")]),
  drop: signature([required("array"), required("rows"), optional("columns")]),
  choosecols: signature([required("array"), required("col_num1"), optional("col_num2")], 2),
  chooserows: signature([required("array"), required("row_num1"), optional("row_num2")], 2),
  filter: signature([required("array"), required("include"), optional("if_empty")]),
  sort: signature([required("array"), optional("sort_index"), optional("sort_order"), optional("by_col")]),
  sortby: signature([
    required("array"),
    required("by_array1"),
    optional("sort_order1"),
    optional("by_array2"),
    optional("sort_order2"),
  ], 3),
  unique: signature([required("array"), optional("by_col"), optional("exactly_once")]),
  munit: signature([required("dimension")]),
  trimrange: signature([required("array"), optional("trim_rows"), optional("trim_cols")]),
};

export const GENERATED_ARRAY_FORMULA_FUNCTION_SIGNATURES = buildFormulaFunctionSignaturesFromDefinitions(
  ARRAY_FUNCTIONS,
);
