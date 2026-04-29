import { FINANCIAL_DEPRECIATION_FUNCTIONS } from "../function-groups/financial-depreciation";
import { FINANCIAL_TVM_FOLLOW_ONS_FUNCTIONS } from "../function-groups/financial-tvm-follow-ons";
import { FINANCIAL_FUNCTIONS } from "../function-groups/financial";
import { createBuiltinFormulaFunctionPack } from "./shared";

export const BUILTIN_FINANCIAL_FUNCTION_PACK = createBuiltinFormulaFunctionPack(
  "builtin-financial",
  [
    ...FINANCIAL_FUNCTIONS,
    ...FINANCIAL_TVM_FOLLOW_ONS_FUNCTIONS,
    ...FINANCIAL_DEPRECIATION_FUNCTIONS,
  ],
);
