import type { FormulaFunctionSignature } from "@msheet/formula/function-definition";
import {
  allowOmittedArguments,
  buildFunctionSignatures,
  opt,
  req,
  sig,
} from "@msheet/formula/function-signature-synthesis";
import { CONVERSION_FUNCTIONS } from "./conversion";

const EXPLICIT_CONVERSION_FORMULA_FUNCTION_SIGNATURES: Readonly<Record<string, FormulaFunctionSignature>> = {
  base: sig([req("number"), req("radix"), opt("min_length")]),
  bin2dec: sig([req("number")]),
  bin2hex: sig([req("number"), opt("places")]),
  bin2oct: sig([req("number"), opt("places")]),
  datevalue: sig([req("date_text")]),
  dec2bin: sig([req("number"), opt("places")]),
  dec2hex: sig([req("number"), opt("places")]),
  dec2oct: sig([req("number"), opt("places")]),
  decimal: sig([req("text"), req("radix")]),
  hex2bin: sig([req("number"), opt("places")]),
  hex2dec: sig([req("number")]),
  hex2oct: sig([req("number"), opt("places")]),
  numbervalue: allowOmittedArguments(sig([
    req("text"),
    opt("decimal_separator"),
    opt("group_separator"),
  ])),
  oct2bin: sig([req("number"), opt("places")]),
  oct2dec: sig([req("number")]),
  oct2hex: sig([req("number"), opt("places")]),
  timevalue: sig([req("time_text")]),
  value: sig([req("text")]),
};

export const CONVERSION_FORMULA_FUNCTION_SIGNATURES = buildFunctionSignatures(
  CONVERSION_FUNCTIONS,
  EXPLICIT_CONVERSION_FORMULA_FUNCTION_SIGNATURES,
);
