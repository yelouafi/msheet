import { pivotSourceInputsChanged } from "./features/pivot-source-changes";
import {readPivotSourceInputs} from "./pivot-source-inputs";
import { ownData, type Immutable } from "./internal/owned-data";
import type { Preparation } from "./internal/command-coordinator";
import type { CalculatedPivot, WorkbookState } from "./model/workbook";
import { CalculationLimitError, type CalculationBudget } from "./model/calculation-limits";

/** Stamp source revisions after all command semantics settle. Manual snapshots
 * retain their original revision unless refreshed by this command. */
export function preparePivotSourceRevisions(base: Immutable<WorkbookState>, candidate: Immutable<WorkbookState>, budget: CalculationBudget,
  retainedPivots: Readonly<Record<string, Immutable<CalculatedPivot>>> = {}): Preparation<WorkbookState> {
  const sources = {...candidate.document.pivotSources};
  let changed = false;
  try {
    for (const [id, source] of Object.entries(sources)) {
      const original = base.document.pivotSources[id];
      if (!original || !pivotSourceInputsChanged(readPivotSourceInputs(base, id), readPivotSourceInputs(candidate, id), budget)) continue;
      const revision = original.revision + 1;
      if (!Number.isSafeInteger(revision) || revision < 1) return {status: "rejected", code: "pivotSourceRevisionLimit", message: "The Pivot source revision cannot advance."};
      sources[id] = ownData({...source, revision}); changed = true;
    }
    if (!changed) return {status: "prepared", state: candidate};
    const pivots = {...candidate.calculation.pivots};
    for (const [id, result] of Object.entries(pivots)) {
      const source = sources[candidate.document.pivotTables[id].sourceId];
      if (source.revision === result.sourceRevision) continue;
      if (source.refreshPolicy === "manual" && (result === base.calculation.pivots[id]
        || (Object.hasOwn(retainedPivots, id) && result === retainedPivots[id]))) continue;
      pivots[id] = ownData({...result, sourceRevision: source.revision,
        sourceSnapshot: {...result.sourceSnapshot, source: {...result.sourceSnapshot.source, revision: source.revision}}});
    }
    return {status: "prepared", state: ownData({...candidate, document: {...candidate.document, pivotSources: sources}, calculation: {...candidate.calculation, pivots}})};
  } catch (error) {
    if (error instanceof CalculationLimitError) return {status: "rejected", code: "calculationLimit", message: error.message};
    throw error;
  }
}
