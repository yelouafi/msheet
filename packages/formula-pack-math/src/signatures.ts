import type {
  FormulaFunctionSignature,
} from "@msheet/formula/function-definition";
import {
  buildFunctionSignatures,
  opt,
  req,
  sig,
} from "@msheet/formula/function-signature-synthesis";
import { MATH_FUNCTIONS } from "./math";
import { MATH_SPECIAL_FUNCTIONS } from "./math-special";

const EXPLICIT_MATH_FORMULA_FUNCTION_SIGNATURES: Readonly<Record<string, FormulaFunctionSignature>> = {
  "erf": sig([req("number1"), opt("number2")]),
  "gcd": sig([req("number1"), opt("number2")], 1),
  "lcm": sig([req("number1"), opt("number2")], 1),
  "multinomial": sig([req("number1"), opt("number2")], 1),
  "seriessum": sig([
    req("number1"),
    req("number2"),
    req("number3"),
    req("number4"),
  ]),
  "sumsq": sig([req("number1"), opt("number2")], 1),
};

export const MATH_FORMULA_FUNCTION_SIGNATURES = buildFunctionSignatures([
  ...MATH_FUNCTIONS,
  ...MATH_SPECIAL_FUNCTIONS,
], EXPLICIT_MATH_FORMULA_FUNCTION_SIGNATURES);
