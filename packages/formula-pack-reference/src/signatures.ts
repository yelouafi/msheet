import type {
  FormulaFunctionSignature,
} from "@msheet/formula/function-definition";
import {
  allowOmittedArguments,
  buildFunctionSignatures,
  opt,
  req,
  sig,
} from "@msheet/formula/function-signature-synthesis";
import { REFERENCE_EXTRAS_FUNCTIONS } from "./reference-extras";
import { REFERENCE_FUNCTIONS } from "./reference";

const EXPLICIT_REFERENCE_FORMULA_FUNCTION_SIGNATURES: Readonly<Record<string, FormulaFunctionSignature>> = {
  hyperlink: allowOmittedArguments(sig([req("link_location"),opt("friendly_name")])),
  address: allowOmittedArguments(sig([
    req("row_num"),
    req("col_num"),
    opt("abs_num"),
    opt("a1"),
    opt("sheet_text"),
  ])),
  areas: sig([req("reference")]),
  choose: sig([
    req("index_num"),
    req("value1"),
    opt("value2"),
  ], 2),
  column: sig([opt("ref")]),
  columns: sig([req("array")]),
  formulatext: sig([req("ref")]),
  getpivotdata: allowOmittedArguments(sig([
    req("data_field"),
    req("pivot_table"),
    opt("field"),
    opt("item"),
  ], 2)),
  index: sig([req("array"), req("row_num"), opt("column_num")]),
  indirect: sig([req("ref_text"), opt("a1")]),
  lookup: sig([req("lookup_value"), req("lookup_array"), opt("return_array")]),
  offset: allowOmittedArguments(sig([
    req("reference"),
    req("rows"),
    req("cols"),
    opt("height"),
    opt("width"),
  ])),
  row: sig([opt("ref")]),
  rows: sig([req("array")]),
};

export const REFERENCE_FORMULA_FUNCTION_SIGNATURES = buildFunctionSignatures([
  ...REFERENCE_FUNCTIONS,
  ...REFERENCE_EXTRAS_FUNCTIONS,
], EXPLICIT_REFERENCE_FORMULA_FUNCTION_SIGNATURES);
