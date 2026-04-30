import { FORMULA_FUNCTION_PACK } from "@msheet/formula-pack-statistics";
import type { FormulaFunctionDefinition } from "../function-definition";

const STATISTICS_DESCRIPTIVE_FUNCTION_IDS = new Set([
  "vara",
  "varpa",
  "stdeva",
  "stdevpa",
  "avedev",
  "devsq",
  "geomean",
  "harmean",
  "standardize",
  "skew",
  "skew.p",
  "kurt",
  "trimmean",
  "mode.mult",
]);

export const STATISTICS_DESCRIPTIVE_FUNCTIONS = (FORMULA_FUNCTION_PACK.functions ?? []).filter(
  (definition) => STATISTICS_DESCRIPTIVE_FUNCTION_IDS.has(definition.id),
) as readonly FormulaFunctionDefinition[];
