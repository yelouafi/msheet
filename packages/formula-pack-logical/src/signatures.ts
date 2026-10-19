import type { FormulaFunctionSignature } from "@msheet/formula/function-definition";
import {
  allowOmittedArguments,
  buildFunctionSignatures,
  opt,
  req,
  sig,
} from "@msheet/formula/function-signature-synthesis";
import { LOGICAL_FUNCTIONS } from "./logical";

const EXPLICIT_LOGICAL_FORMULA_FUNCTION_SIGNATURES: Readonly<Record<string, FormulaFunctionSignature>> = {
  and: sig([req("logical1"), opt("logical2")], 1),
  false: sig([]),
  if: sig([req("logical_test"), req("value_if_true"), opt("value_if_false")]),
  ifs: allowOmittedArguments(sig(
    [
      req("logical_test1"),
      req("value_if_true1"),
      opt("logical_test2"),
      opt("value_if_true2"),
    ],
    2,
  )),
  iferror: sig([req("value"), req("value_if_error")]),
  ifna: sig([req("value"), req("value_if_na")]),
  lambda: sig([opt("parameter1"), req("calculation")]),
  let: allowOmittedArguments(sig([req("name1"), req("value1"), req("calculation")], 0)),
  not: sig([req("logical")]),
  or: sig([req("logical1"), opt("logical2")], 1),
  switch: allowOmittedArguments(sig([
    req("expression"),
    req("value1"),
    req("result1"),
    opt("default_or_value2"),
    opt("result2"),
  ], 3)),
  true: sig([]),
  xor: sig([req("logical1"), opt("logical2")], 1),
};

export const LOGICAL_FORMULA_FUNCTION_SIGNATURES = buildFunctionSignatures(
  LOGICAL_FUNCTIONS,
  EXPLICIT_LOGICAL_FORMULA_FUNCTION_SIGNATURES,
);
