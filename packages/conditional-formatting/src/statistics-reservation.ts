import type { ConditionalFormatRule } from "@msheet/core/types";
import { runConditionalFormatRead } from "./cell-reader";
import type { ConditionalFormatEvaluationOptions } from "./types";

export function reserveConditionalStatistics(rule: ConditionalFormatRule, options: ConditionalFormatEvaluationOptions): void {
  if (options.reserveStatistics) runConditionalFormatRead(options, () => options.reserveStatistics!(rule.ranges));
}
