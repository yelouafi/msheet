import { pivotSourceInputsChanged, type PivotSourceInputs } from "./features/pivot-source-changes";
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
  function inputs(state: Immutable<WorkbookState>, id: string): PivotSourceInputs {
    const source = state.document.pivotSources[id];
    const table = source.kind === "table" ? state.document.tables[source.tableId] : undefined;
    const sheetId = source.kind !== "table" ? source.sheetId : table?.sheetId;
    return {source, table, sheet: sheetId === undefined ? undefined : state.document.sheets[sheetId],
      calculated: sheetId === undefined ? null : state.calculation.cells[sheetId] ?? null,
      generated: sheetId === undefined ? undefined : state.calculation.generated[sheetId]};
  }
  try {
    for (const [id, source] of Object.entries(sources)) {
      const original = base.document.pivotSources[id];
      if (!original || !pivotSourceInputsChanged(inputs(base, id), inputs(candidate, id), budget)) continue;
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
