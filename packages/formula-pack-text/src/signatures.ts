import type { FormulaFunctionSignature } from "@msheet/formula/function-definition";
import {
  allowOmittedArguments,
  buildFunctionSignatures,
  opt,
  req,
  sig,
} from "@msheet/formula/function-signature-synthesis";
import { TEXT_FUNCTIONS } from "./text";

const EXPLICIT_TEXT_FORMULA_FUNCTION_SIGNATURES: Readonly<Record<string, FormulaFunctionSignature>> = {
  arabic: sig([req("text")]),
  unichar: sig([req("number")]),
  unicode: sig([req("text")]),
  char: sig([req("number")]),
  code: sig([req("text")]),
  concatenate: sig([req("text1"), opt("text2")], 1),
  textjoin: sig([
    req("delimiter"),
    req("ignore_empty"),
    req("text1"),
    opt("text2"),
  ], 3),
  textbefore: allowOmittedArguments(sig([
    req("text"),
    req("delimiter"),
    opt("instance_num"),
    opt("match_mode"),
    opt("match_end"),
    opt("if_not_found"),
  ])),
  textafter: allowOmittedArguments(sig([
    req("text"),
    req("delimiter"),
    opt("instance_num"),
    opt("match_mode"),
    opt("match_end"),
    opt("if_not_found"),
  ])),
  exact: sig([req("text1"), req("text2")]),
  substitute: sig([
    req("text"),
    req("old_text"),
    req("new_text"),
    opt("instance_num"),
  ]),
  replace: sig([
    req("old_text"),
    req("start_num"),
    req("num_chars"),
    req("new_text"),
  ]),
  find: sig([req("find_text"), req("within_text"), opt("start_num")]),
  search: sig([req("find_text"), req("within_text"), opt("start_num")]),
  rept: sig([req("text"), req("number_times")]),
  roman: sig([req("number"), opt("form")]),
  t: sig([req("value")]),
  textsplit: allowOmittedArguments(sig([
    req("text"),
    req("col_delimiter"),
    opt("row_delimiter"),
    opt("ignore_empty"),
    opt("match_mode"),
    opt("pad_with"),
  ])),
  valuetotext: sig([req("value"), opt("format")]),
  arraytotext: sig([req("array"), opt("format")]),
  regexextract: allowOmittedArguments(sig([
    req("text"),
    req("regular_expression"),
    opt("return_mode"),
    opt("case_sensitivity"),
  ])),
  regexreplace: allowOmittedArguments(sig([
    req("text"),
    req("regular_expression"),
    req("replacement"),
    opt("occurrence"),
    opt("case_sensitivity"),
  ])),
  regextest: sig([
    req("text"),
    req("regular_expression"),
    opt("case_sensitivity"),
  ]),
  regexmatch: sig([req("text"), req("regular_expression")]),
  bahttext: sig([req("number")]),
};

export const TEXT_FORMULA_FUNCTION_SIGNATURES = buildFunctionSignatures(
  TEXT_FUNCTIONS,
  EXPLICIT_TEXT_FORMULA_FUNCTION_SIGNATURES,
);
