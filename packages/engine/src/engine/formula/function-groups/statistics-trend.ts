import { FORMULA_FUNCTION_PACK } from "@msheet/formula-pack-statistics";
import type { FormulaFunctionDefinition } from "../function-definition";

const STATISTICS_TREND_FUNCTION_IDS = new Set([
  "forecast",
  "forecast.ets",
  "forecast.ets.confint",
  "forecast.ets.seasonality",
  "forecast.ets.stat",
  "linest",
  "logest",
  "trend",
  "growth",
]);

export const STATISTICS_TREND_FUNCTIONS = (FORMULA_FUNCTION_PACK.functions ?? []).filter(
  (definition) => STATISTICS_TREND_FUNCTION_IDS.has(definition.id),
) as readonly FormulaFunctionDefinition[];
