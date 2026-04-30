import type { FormulaFunctionSignature } from "@msheet/formula/function-definition";
import {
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
  not: sig([req("logical")]),
  or: sig([req("logical1"), opt("logical2")], 1),
  true: sig([]),
  xor: sig([req("logical1"), opt("logical2")], 1),
};

export const LOGICAL_FORMULA_FUNCTION_SIGNATURES = buildFunctionSignatures(
  LOGICAL_FUNCTIONS,
  EXPLICIT_LOGICAL_FORMULA_FUNCTION_SIGNATURES,
);
