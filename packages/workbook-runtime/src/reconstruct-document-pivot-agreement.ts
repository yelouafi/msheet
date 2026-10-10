import { PivotSourceResolutionError } from "@msheet/pivot";
import { ownData, type Immutable } from "./internal/owned-data";
import { validateDocumentDerivedData } from "./model/document-derived-data";
import type { CalculationBudget } from "./model/calculation-limits";
import type { CalculatedPivot, WorkbookState } from "./model/workbook";
import { captureCandidatePivotSource } from "./prepare-pivot-refresh";

/** Saved logical data may omit undefined properties that a fresh capture has,
 * so agreement is the tolerant comparison loading always used. */
function agrees(saved: unknown, rebuilt: unknown, budget: CalculationBudget): boolean {
  try { validateDocumentDerivedData(saved, rebuilt, budget); return true; }
  catch (error) { if (error instanceof TypeError) return false; throw error; }
}

/** Whether the retained source snapshot of this Pivot matches its source as
 * the given state currently reads it. A source that no longer resolves
 * disagrees. */
function snapshotAgrees(state: Immutable<WorkbookState>, pivot: Immutable<CalculatedPivot>, sourceId: string,
  captures: Map<string, ReturnType<typeof captureCandidatePivotSource> | null>, budget: CalculationBudget): boolean {
  let capture = captures.get(sourceId);
  if (capture === undefined) {
    try { capture = captureCandidatePivotSource(state, sourceId, budget); }
    catch (error) { if (!(error instanceof PivotSourceResolutionError)) throw error; capture = null; }
    captures.set(sourceId, capture);
  }
  return capture !== null && agrees(pivot.sourceSnapshot, capture, budget);
}

/** Before the settle loop: an automatic Pivot is refreshed by that loop only
 * when its source inputs changed or when it is not the retained base result.
 * The loop therefore trusts a saved result whose inputs are unchanged, which
 * is sound only if the saved snapshot matches the saved source cells. A Pivot
 * whose snapshot does not is withheld from the base state, so the loop treats
 * it as new and refreshes it. */
export function withholdInconsistentAutomaticPivots(saved: Immutable<WorkbookState>, budget: CalculationBudget): Immutable<WorkbookState> {
  const captures = new Map<string, ReturnType<typeof captureCandidatePivotSource> | null>();
  let pivots: Record<string, Immutable<CalculatedPivot>> | undefined;
  for (const [id, pivot] of Object.entries(saved.calculation.pivots)) {
    const sourceId = saved.document.pivotTables[id].sourceId;
    if (saved.document.pivotSources[sourceId].refreshPolicy !== "onSourceChange") continue;
    if (snapshotAgrees(saved, pivot, sourceId, captures, budget)) continue;
    pivots ??= {...saved.calculation.pivots};
    delete pivots[id];
  }
  return pivots ? ownData({...saved, calculation: {...saved.calculation, pivots}}) : saved;
}

/** After the settle loop: a manual Pivot whose result carries the current
 * source revision promises agreement with the recalculated source. Where it
 * does not, advance the source revision exactly as a live source edit does,
 * so the report shows as out of date instead of being silently trusted. */
export function advanceDisagreeingManualRevisions(state: Immutable<WorkbookState>, budget: CalculationBudget): Immutable<WorkbookState> {
  const captures = new Map<string, ReturnType<typeof captureCandidatePivotSource> | null>();
  const advance = new Set<string>();
  for (const [id, pivot] of Object.entries(state.calculation.pivots)) {
    const sourceId = state.document.pivotTables[id].sourceId, source = state.document.pivotSources[sourceId];
    if (source.refreshPolicy !== "manual" || pivot.sourceRevision !== source.revision || advance.has(sourceId)) continue;
    if (!snapshotAgrees(state, pivot, sourceId, captures, budget)) advance.add(sourceId);
  }
  if (!advance.size) return state;
  const sources = {...state.document.pivotSources};
  for (const sourceId of advance) {
    const revision = sources[sourceId].revision + 1;
    if (!Number.isSafeInteger(revision)) throw new TypeError("The Pivot source revision cannot advance.");
    sources[sourceId] = ownData({...sources[sourceId], revision});
  }
  return ownData({...state, document: {...state.document, pivotSources: sources}});
}

/** Reports (not sources) whose recalculated result or source revision differs
 * from the saved one. The revision of a result follows its refresh, never the
 * report's data, so it is not compared. `disagreeing` lists reports whose saved
 * output already differed from its recomputation when decoded. */
export function countChangedPivots(saved: Immutable<WorkbookState>, state: Immutable<WorkbookState>, budget: CalculationBudget,
  disagreeing: readonly string[] = []): number {
  let changed = 0;
  for (const [id, before] of Object.entries(saved.calculation.pivots)) {
    budget.charge("maxCellReads", 1);
    if (disagreeing.includes(id)) { changed++; continue; }
    const sourceId = saved.document.pivotTables[id].sourceId, after = state.calculation.pivots[id];
    if (saved.document.pivotSources[sourceId].revision !== state.document.pivotSources[sourceId].revision || !after) { changed++; continue; }
    if (after === before) continue;
    const {resultRevision: _before, ...left} = before, {resultRevision: _after, ...right} = after;
    if (!agrees(left, right, budget)) changed++;
  }
  return changed;
}
