import type { FormulaFunctionSignature } from "@msheet/formula/function-definition";
import {
  allowOmittedArguments,
  buildFunctionSignatures,
  opt,
  req,
  sig,
} from "@msheet/formula/function-signature-synthesis";
import { DATABASE_FUNCTIONS } from "./database";

const STANDARD_DATABASE_SIGNATURE = sig([
  req("database"),
  req("field"),
  req("criteria"),
]);

const DATABASE_COUNT_SIGNATURE = allowOmittedArguments(sig([
  req("database"),
  opt("field"),
  req("criteria"),
]));

const EXPLICIT_DATABASE_FORMULA_FUNCTION_SIGNATURES: Readonly<Record<string, FormulaFunctionSignature>> = {
  daverage: STANDARD_DATABASE_SIGNATURE,
  dcount: DATABASE_COUNT_SIGNATURE,
  dcounta: DATABASE_COUNT_SIGNATURE,
  dget: STANDARD_DATABASE_SIGNATURE,
  dmax: STANDARD_DATABASE_SIGNATURE,
  dmin: STANDARD_DATABASE_SIGNATURE,
  dproduct: STANDARD_DATABASE_SIGNATURE,
  dstdev: STANDARD_DATABASE_SIGNATURE,
  dstdevp: STANDARD_DATABASE_SIGNATURE,
  dsum: STANDARD_DATABASE_SIGNATURE,
  dvar: STANDARD_DATABASE_SIGNATURE,
  dvarp: STANDARD_DATABASE_SIGNATURE,
};

export const DATABASE_FORMULA_FUNCTION_SIGNATURES = buildFunctionSignatures(
  DATABASE_FUNCTIONS,
  EXPLICIT_DATABASE_FORMULA_FUNCTION_SIGNATURES,
);
