import type { FormulaFunctionSignature } from "@msheet/formula/function-definition";
import {
  buildFunctionSignatures,
  opt,
  req,
  sig,
} from "@msheet/formula/function-signature-synthesis";
import { ENGINEERING_BESSEL_FUNCTIONS } from "./engineering-bessel";
import { ENGINEERING_COMPLEX_CORE_FUNCTIONS } from "./engineering-complex-core";
import { ENGINEERING_CONVERT_FUNCTIONS } from "./engineering-convert";

const ENGINEERING_FUNCTIONS = [
  ...ENGINEERING_CONVERT_FUNCTIONS,
  ...ENGINEERING_COMPLEX_CORE_FUNCTIONS,
  ...ENGINEERING_BESSEL_FUNCTIONS,
];

const COMPLEX_UNARY_FUNCTION_IDS = [
  "imreal",
  "imaginary",
  "imabs",
  "imargument",
  "imconjugate",
  "imexp",
  "imln",
  "imlog10",
  "imlog2",
  "imsqrt",
  "imsin",
  "imcos",
  "imtan",
  "imcot",
  "imcsc",
  "imsec",
  "imsinh",
  "imcosh",
  "imtanh",
  "imcoth",
  "imcsch",
  "imsech",
] as const;

const COMPLEX_UNARY_SIGNATURES = Object.fromEntries(
  COMPLEX_UNARY_FUNCTION_IDS.map((functionId) => [functionId, sig([req("inumber")])]),
);

const EXPLICIT_ENGINEERING_FORMULA_FUNCTION_SIGNATURES: Readonly<Record<string, FormulaFunctionSignature>> = {
  ...COMPLEX_UNARY_SIGNATURES,
  besseli: sig([req("x"), req("n")]),
  besselj: sig([req("x"), req("n")]),
  besselk: sig([req("x"), req("n")]),
  bessely: sig([req("x"), req("n")]),
  complex: sig([req("real_num"), req("i_num"), opt("suffix")]),
  convert: sig([req("number"), req("from_unit"), req("to_unit")]),
  imdiv: sig([req("inumber1"), req("inumber2")]),
  impower: sig([req("inumber"), req("number")]),
  improduct: sig([req("inumber1"), opt("inumber2")], 1),
  imsub: sig([req("inumber1"), req("inumber2")]),
  imsum: sig([req("inumber1"), opt("inumber2")], 1),
};

export const ENGINEERING_FORMULA_FUNCTION_SIGNATURES = buildFunctionSignatures(
  ENGINEERING_FUNCTIONS,
  EXPLICIT_ENGINEERING_FORMULA_FUNCTION_SIGNATURES,
);
