import type { FormulaFunctionSignature } from "@msheet/formula/function-definition";
import {
  buildFunctionSignatures,
  opt,
  req,
  sig,
} from "@msheet/formula/function-signature-synthesis";
import { ARRAY_REDUCERS_FUNCTIONS } from "./array-reducers";

const EXPLICIT_ARRAY_REDUCERS_FORMULA_FUNCTION_SIGNATURES: Readonly<
  Record<string, FormulaFunctionSignature>
> = {
  array_constrain: sig([req("input_range"), req("num_rows"), req("num_cols")]),
  flatten: sig([req("range1"), opt("range2")], 1),
  frequency: sig([req("data_array"), req("bins_array")]),
  sumx2my2: sig([req("array_x"), req("array_y")]),
  sumx2py2: sig([req("array_x"), req("array_y")]),
  sumxmy2: sig([req("array_x"), req("array_y")]),
};

export const ARRAY_REDUCERS_FORMULA_FUNCTION_SIGNATURES = buildFunctionSignatures(
  ARRAY_REDUCERS_FUNCTIONS,
  EXPLICIT_ARRAY_REDUCERS_FORMULA_FUNCTION_SIGNATURES,
);
