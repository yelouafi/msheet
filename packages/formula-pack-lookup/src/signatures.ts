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
import { LOOKUP_FUNCTIONS } from "./lookup";

const EXPLICIT_LOOKUP_FORMULA_FUNCTION_SIGNATURES: Readonly<Record<string, FormulaFunctionSignature>> = {
  hlookup: sig([
    req("lookup_value"),
    req("table_array"),
    req("row_index_num"),
    opt("range_lookup"),
  ]),
  match: sig([req("lookup_value"), req("lookup_array"), opt("match_type")]),
  vlookup: sig([
    req("lookup_value"),
    req("table_array"),
    req("col_index_num"),
    opt("range_lookup"),
  ]),
  xlookup: allowOmittedArguments(sig([
    req("lookup_value"),
    req("lookup_array"),
    req("return_array"),
    opt("if_not_found"),
    opt("match_mode"),
    opt("search_mode"),
  ])),
  xmatch: allowOmittedArguments(sig([
    req("lookup_value"),
    req("lookup_array"),
    opt("match_mode"),
    opt("search_mode"),
  ])),
};

export const LOOKUP_FORMULA_FUNCTION_SIGNATURES = buildFunctionSignatures([
  ...LOOKUP_FUNCTIONS,
], EXPLICIT_LOOKUP_FORMULA_FUNCTION_SIGNATURES);
