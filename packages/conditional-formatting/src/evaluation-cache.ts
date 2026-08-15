import type { ConditionalFormatEvaluationCache } from "./types";

export function createConditionalFormatEvaluationCache(): ConditionalFormatEvaluationCache {
  return {
    duplicateValueCounts: new WeakMap(),
    colorScaleStats: new WeakMap(),
    dataBarStats: new WeakMap(),
    rankedValueCutoffs: new WeakMap(),
    averageValues: new WeakMap(),
  };
}
