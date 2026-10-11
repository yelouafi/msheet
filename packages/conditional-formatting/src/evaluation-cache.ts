import type { ConditionalFormatRule } from "@msheet/core/types";
import type { ConditionalFormatEvaluationCache, ConditionalFormatEvaluationOptions } from "./types";
import { assertConditionalFormatReads } from "./cell-reader";

const snapshotCaches = new WeakMap<ConditionalFormatEvaluationCache, WeakMap<object, ConditionalFormatEvaluationCache>>();

/** Scope statistics to both cell and formula snapshots. Either can change
 * independently while callers reuse their outer cache container. */
export function getConditionalFormatEvaluationCache(options: ConditionalFormatEvaluationOptions): ConditionalFormatEvaluationCache | undefined {
  assertConditionalFormatReads(options);
  let cache = options.cache;
  if (!cache) return undefined;
  for (const identity of [options.getCellData, options.resolveFormula, options.resolveNameFormula]) {
    if (!identity) continue;
    let snapshots = snapshotCaches.get(cache);
    if (!snapshots) { snapshots = new WeakMap(); snapshotCaches.set(cache, snapshots); }
    let scoped = snapshots.get(identity);
    if (!scoped) { scoped = createConditionalFormatEvaluationCache(); snapshots.set(identity, scoped); }
    cache = scoped;
  }
  return cache;
}

export function createConditionalFormatEvaluationCache(): ConditionalFormatEvaluationCache {
  return {
    duplicateValueCounts: new WeakMap(),
    colorScaleStats: new WeakMap(),
    dataBarStats: new WeakMap(),
    iconSetStats: new WeakMap(),
    rankedValueCutoffs: new WeakMap(),
    averageValues: new WeakMap(),
    replays: new WeakMap(),
  };
}

/** Called when a statistic is served from the cache: charges again what building it charged. */
export function replayStatisticsCharges(rule: ConditionalFormatRule, options: ConditionalFormatEvaluationOptions): void {
  getConditionalFormatEvaluationCache(options)?.replays.get(rule)?.();
}

/** Called when a statistic is about to be built; call the result with the rule once the statistic is cached. */
export function recordStatisticsCharges(options: ConditionalFormatEvaluationOptions): (rule: ConditionalFormatRule) => void {
  const stop = options.recordCharges?.();
  return rule => {
    const replay = stop?.();
    if (replay) getConditionalFormatEvaluationCache(options)?.replays.set(rule, replay);
  };
}
