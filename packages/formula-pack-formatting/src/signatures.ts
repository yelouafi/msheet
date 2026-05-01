import type { FormulaFunctionSignature } from "@msheet/formula/function-definition";
import {
  allowOmittedArguments,
  buildFunctionSignatures,
  opt,
  req,
  sig,
} from "@msheet/formula/function-signature-synthesis";
import { FORMATTING_FUNCTIONS } from "./formatting";

const EXPLICIT_FORMATTING_FORMULA_FUNCTION_SIGNATURES: Readonly<Record<string, FormulaFunctionSignature>> = {
  TEXT: sig([req("value"), req("format_text")]),
  DOLLAR: sig([req("number"), opt("decimals")]),
  FIXED: allowOmittedArguments(sig([req("number"), opt("decimals"), opt("no_commas")])),
};

export const FORMATTING_FORMULA_FUNCTION_SIGNATURES = buildFunctionSignatures(
  FORMATTING_FUNCTIONS,
  EXPLICIT_FORMATTING_FORMULA_FUNCTION_SIGNATURES,
);
