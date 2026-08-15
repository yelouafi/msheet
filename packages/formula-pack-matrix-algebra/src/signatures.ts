import type { FormulaFunctionSignature } from "@msheet/formula/function-definition";
import {
  buildFunctionSignatures,
  req,
  sig,
} from "@msheet/formula/function-signature-synthesis";
import { MATRIX_ALGEBRA_FUNCTIONS } from "./matrix-algebra";

const EXPLICIT_MATRIX_ALGEBRA_FORMULA_FUNCTION_SIGNATURES: Readonly<Record<string, FormulaFunctionSignature>> = {
  mdeterm: sig([req("array")]),
  minverse: sig([req("array")]),
  mmult: sig([req("array1"), req("array2")]),
};

export const MATRIX_ALGEBRA_FORMULA_FUNCTION_SIGNATURES = buildFunctionSignatures(
  MATRIX_ALGEBRA_FUNCTIONS,
  EXPLICIT_MATRIX_ALGEBRA_FORMULA_FUNCTION_SIGNATURES,
);
