import { FINANCIAL_DEPRECIATION_FUNCTIONS } from "./financial-depreciation";
import { FINANCIAL_TVM_FOLLOW_ONS_FUNCTIONS } from "./financial-tvm-follow-ons";
import { FINANCIAL_FUNCTIONS } from "./financial";

export const FINANCIAL_FORMULA_FUNCTIONS = [
  ...FINANCIAL_FUNCTIONS,
  ...FINANCIAL_TVM_FOLLOW_ONS_FUNCTIONS,
  ...FINANCIAL_DEPRECIATION_FUNCTIONS,
];
