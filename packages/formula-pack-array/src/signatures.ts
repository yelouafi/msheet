import type { FormulaFunctionSignature } from "@msheet/formula/function-definition";
import {
  allowOmittedArguments,
  buildFunctionSignatures,
  opt,
  req,
  sig,
} from "@msheet/formula/function-signature-synthesis";
import { ARRAY_FUNCTIONS } from "./array";

const EXPLICIT_ARRAY_FORMULA_FUNCTION_SIGNATURES: Readonly<Record<string, FormulaFunctionSignature>> = {
  randarray: allowOmittedArguments(sig([
    opt("rows"),
    opt("columns"),
    opt("min"),
    opt("max"),
    opt("whole_number"),
  ])),
  sequence: allowOmittedArguments(sig([
    req("rows"),
    opt("columns"),
    opt("start"),
    opt("step"),
  ])),
  expand: allowOmittedArguments(sig([
    req("array"),
    req("rows"),
    opt("columns"),
    opt("pad_with"),
  ])),
  transpose: sig([req("array")]),
  tocol: allowOmittedArguments(sig([req("array"), opt("ignore"), opt("scan_by_column")])),
  torow: allowOmittedArguments(sig([req("array"), opt("ignore"), opt("scan_by_column")])),
  wraprows: sig([req("vector"), req("wrap_count"), opt("pad_with")]),
  wrapcols: sig([req("vector"), req("wrap_count"), opt("pad_with")]),
  makearray: sig([req("rows"), req("columns"), req("lambda")]),
  byrow: sig([req("array"), req("lambda")]),
  bycol: sig([req("array"), req("lambda")]),
  map: sig([req("array1"), req("lambda_or_array2")], 1),
  reduce: allowOmittedArguments(sig([req("initial_value"), req("array"), req("lambda")])),
  scan: allowOmittedArguments(sig([req("initial_value"), req("array"), req("lambda")])),
  hstack: sig([req("array1"), opt("array2")], 1),
  vstack: sig([req("array1"), opt("array2")], 1),
  take: allowOmittedArguments(sig([req("array"), req("rows"), opt("columns")])),
  drop: allowOmittedArguments(sig([req("array"), req("rows"), opt("columns")])),
  choosecols: sig([req("array"), req("col_num1"), opt("col_num2")], 2),
  chooserows: sig([req("array"), req("row_num1"), opt("row_num2")], 2),
  filter: sig([req("array"), req("include"), opt("if_empty")]),
  sort: allowOmittedArguments(sig([req("array"), opt("sort_index"), opt("sort_order"), opt("by_col")])),
  sortby: allowOmittedArguments(sig([
    req("array"),
    req("by_array1"),
    opt("sort_order1"),
    opt("by_array2"),
    opt("sort_order2"),
  ], 3)),
  unique: allowOmittedArguments(sig([req("array"), opt("by_col"), opt("exactly_once")])),
  munit: sig([req("dimension")]),
  trimrange: allowOmittedArguments(sig([req("array"), opt("trim_rows"), opt("trim_cols")])),
};

export const ARRAY_FORMULA_FUNCTION_SIGNATURES = buildFunctionSignatures(
  ARRAY_FUNCTIONS,
  EXPLICIT_ARRAY_FORMULA_FUNCTION_SIGNATURES,
);
