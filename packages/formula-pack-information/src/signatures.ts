import type { FormulaFunctionSignature } from "@msheet/formula/function-definition";
import {
  buildFunctionSignatures,
  req,
  sig,
} from "@msheet/formula/function-signature-synthesis";
import { INFORMATION_FUNCTIONS } from "./information";

const EXPLICIT_INFORMATION_FORMULA_FUNCTION_SIGNATURES: Readonly<Record<string, FormulaFunctionSignature>> = {
  errortype: sig([req("error_val")]),
  isblank: sig([req("value")]),
  iserr: sig([req("value")]),
  iserror: sig([req("value")]),
  iseven: sig([req("number")]),
  isformula: sig([req("reference")]),
  islogical: sig([req("value")]),
  isna: sig([req("value")]),
  isnontext: sig([req("value")]),
  isnumber: sig([req("value")]),
  isodd: sig([req("number")]),
  isref: sig([req("value")]),
  istext: sig([req("value")]),
  n: sig([req("value")]),
  na: sig([]),
  type: sig([req("value")]),
};

export const INFORMATION_FORMULA_FUNCTION_SIGNATURES = buildFunctionSignatures(
  INFORMATION_FUNCTIONS,
  EXPLICIT_INFORMATION_FORMULA_FUNCTION_SIGNATURES,
);
