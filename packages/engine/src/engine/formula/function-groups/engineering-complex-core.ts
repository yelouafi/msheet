import { FORMULA_FUNCTION_PACK } from "@msheet/formula-pack-engineering";
import type { FormulaFunctionDefinition } from "../function-definition";

const ENGINEERING_COMPLEX_CORE_FUNCTION_IDS = new Set([
  "complex",
  "imreal",
  "imaginary",
  "imabs",
  "imargument",
  "imconjugate",
  "imsum",
  "imsub",
  "imexp",
  "imln",
  "imlog10",
  "imlog2",
  "imsqrt",
  "impower",
  "imdiv",
  "improduct",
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
]);

export const ENGINEERING_COMPLEX_CORE_FUNCTIONS =
  (FORMULA_FUNCTION_PACK.functions ?? []).filter((definition) => (
    ENGINEERING_COMPLEX_CORE_FUNCTION_IDS.has(definition.id)
  )) as readonly FormulaFunctionDefinition[];
