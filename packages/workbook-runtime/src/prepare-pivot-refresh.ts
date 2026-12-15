import {orderPivotRefreshIds} from "./features/pivot-refresh-order";
import {PivotExecutorError} from "./features/pivot-executor-error";
import {numberBackend, type NumericBackend} from "@msheet/core/numeric";
import { createPivotGeneratedRegion, PivotComputationError, PivotSourceResolutionError } from "@msheet/pivot";
import { preparePivotCalculation } from "./features/pivot-calculation";
import { preparePivotSource } from "./features/pivot-source";
import { preparePivotPlacement } from "./features/pivot-placement";
import { ownData, type Immutable } from "./internal/owned-data";
import { CalculationLimitError, isolatedComputationBudget, type CalculationBudget } from "./model/calculation-limits";
import type { CalculatedPivot, WorkbookState } from "./model/workbook";
import type { CommandRejection } from "./command-rejection";
import { runPivotCalculationPlan, type PivotCalculationPlan } from "./internal/pivot-calculation-plan";

type PivotCalculation = ReturnType<typeof preparePivotCalculation>;
export interface PreparedPivotRefresh {
  readonly status: "prepared";
  readonly results: Readonly<Record<string, PivotCalculation>>;
  readonly grids: Readonly<Record<string, {readonly rows: number; readonly cols: number}>>;
}
const preparedCandidates = new WeakMap<object, Immutable<WorkbookState>>();

export function isPivotRefreshFor(proposal: PreparedPivotRefresh, candidate: Immutable<WorkbookState>): boolean {
  return preparedCandidates.get(proposal) === candidate;
}

export function captureCandidatePivotSource(candidate: Immutable<WorkbookState>, sourceId: string, budget: CalculationBudget) {
  const document = candidate.document, source = document.pivotSources[sourceId];
  if (!source) throw new PivotSourceResolutionError("invalidSource", "The PivotTable source does not exist.", sourceId);
  const table = source.kind === "table" ? document.tables[source.tableId] : undefined;
  const sheetId = source.kind !== "table" ? source.sheetId : table?.sheetId;
  return preparePivotSource({source, table, sheet: sheetId === undefined ? undefined : document.sheets[sheetId],
    calculatedCells: sheetId === undefined ? null : candidate.calculation.cells[sheetId] ?? null,
    generated: sheetId === undefined ? undefined : candidate.calculation.generated[sheetId], budget});
}

/** Captured computations are reusable only for their exact candidate. Recoverable
 * failures belong to individual Pivots; exhausting the shared budget is terminal. */
export interface PivotRefreshAttempts {
  readonly status: "captured";
  readonly results: Readonly<Record<string, PivotCalculation>>;
  readonly failures: Readonly<Record<string, CommandRejection>>;
}
/** Definition-only edits of manual reports consume their published capture.
 * Key by report: siblings sharing a source may retain different revisions. */
export type RetainedPivotSources = Readonly<Record<string, Immutable<CalculatedPivot>["sourceSnapshot"]>>;
const attemptCandidates = new WeakMap<object, Immutable<WorkbookState>>();

export function preparePivotRefreshAttempts(
  ...args: Parameters<typeof planPivotRefreshAttempts>
): CommandRejection | PivotRefreshAttempts {
  return runPivotCalculationPlan(planPivotRefreshAttempts(...args));
}

export function* planPivotRefreshAttempts(
  candidate: Immutable<WorkbookState>, refreshIds: readonly string[], budget: CalculationBudget,
  retainedSources: RetainedPivotSources = {}, numericBackend: NumericBackend = numberBackend,
): PivotCalculationPlan<CommandRejection | PivotRefreshAttempts> {
  const document = candidate.document, ids = orderPivotRefreshIds(document.pivotTables, document.sheetOrder, refreshIds, budget);
  const results: Record<string, PivotCalculation> = Object.create(null);
  const failures: Record<string, CommandRejection> = Object.create(null);
  const sources = new Map<string, RetainedPivotSources[string] | CommandRejection>();
  for (const id of ids) {
    const pivot = document.pivotTables[id];
    if (!pivot) return {status: "rejected", code: "missingPivot", message: "The PivotTable does not exist."};
    if (!document.pivotSources[pivot.sourceId]) return {status: "rejected", code: "missingPivotSource", message: "The PivotTable source does not exist."};
  }
  for (const id of ids) {
    const pivot = document.pivotTables[id];
    try {
      let captured = Object.hasOwn(retainedSources, id) ? retainedSources[id] : sources.get(pivot.sourceId);
      if (!captured) {
        try { captured = captureCandidatePivotSource(candidate, pivot.sourceId, budget); }
        catch (error) {
          if (!(error instanceof PivotSourceResolutionError)) throw error;
          captured = {status: "rejected", code: error.code, message: error.message};
        }
        sources.set(pivot.sourceId, captured);
      }
      if ("status" in captured) { failures[id] = captured; continue; }
      results[id] = yield {source: captured, definition: pivot.definition, locale: document.settings.locale, budget: isolatedComputationBudget(budget), numericBackend};
    } catch (error) {
      if (error instanceof CalculationLimitError) return {status: "rejected", code: "calculationLimit", message: error.message};
      if (error instanceof PivotExecutorError) return {status: "rejected", code: "computation", message: error.message, pivotTableId: id, sourceId: pivot.sourceId};
      if (!(error instanceof PivotComputationError)) throw error;
      failures[id] = {status: "rejected", code: error.code, message: error.message};
    }
  }
  const attempts = ownData({status: "captured" as const, results, failures});
  attemptCandidates.set(attempts, candidate);
  return attempts;
}

/** Place a subset simultaneously without recomputing its captured results. */
export function preparePivotRefreshFromAttempts(
  candidate: Immutable<WorkbookState>, attempts: PivotRefreshAttempts, refreshIds: readonly string[],
): CommandRejection | PreparedPivotRefresh {
  if (attemptCandidates.get(attempts) !== candidate)
    return {status: "rejected", code: "stalePivotRefresh", message: "Pivot computations do not belong to this candidate."};
  const document = candidate.document, ids = [...new Set(refreshIds)];
  const results: Record<string, PivotCalculation> = Object.create(null);
  const grids: Record<string, {rows: number; cols: number}> = Object.create(null);
  for (const id of ids) {
    if (attempts.failures[id]) return attempts.failures[id];
    if (!attempts.results[id]) return {status: "rejected", code: "missingPivotComputation", message: "The PivotTable was not computed for this candidate."};
    results[id] = attempts.results[id];
  }
  // Refreshed siblings contribute proposed extents, unrefreshed ones cached extents.
  const regions = Object.values(document.pivotTables).flatMap(pivot => {
    const layout = results[pivot.id]?.layout ?? candidate.calculation.pivots[pivot.id]?.layout;
    return layout?.width && layout.height ? [{id: pivot.id, ...createPivotGeneratedRegion(pivot.sheetId, pivot.anchor, layout)}] : [];
  });
  for (const id of ids) {
    const pivot = document.pivotTables[id], source = document.pivotSources[pivot.sourceId];
    const sourceRegion = source.kind === "range" ? {id: source.id, sheetId: source.sheetId, range: source.range}
      : source.kind === "region" ? (source.dataRange ? {id: source.id, sheetId: source.sheetId, range: source.dataRange} : null) : document.tables[source.tableId];
    const placed = preparePivotPlacement({pivotId: id, sheetId: pivot.sheetId, anchor: pivot.anchor, layout: results[id].layout,
      sheet: document.sheets[pivot.sheetId], calculatedCells: candidate.calculation.cells[pivot.sheetId] ?? null,
      source: sourceRegion, tables: Object.values(document.tables), pivots: regions});
    if (placed.status === "rejected") return placed;
    const previous = grids[pivot.sheetId];
    grids[pivot.sheetId] = {rows: Math.max(previous?.rows ?? 0, placed.gridRows), cols: Math.max(previous?.cols ?? 0, placed.gridCols)};
  }
  const proposal = ownData({status: "prepared" as const, results, grids});
  preparedCandidates.set(proposal, candidate);
  return proposal;
}

/** Prepare one simultaneous refresh proposal. Nothing publishes or consumes revisions. */
export function preparePivotRefresh(
  candidate: Immutable<WorkbookState>, refreshIds: readonly string[], budget: CalculationBudget, numericBackend: NumericBackend = numberBackend,
): CommandRejection | PreparedPivotRefresh {
  const attempts = preparePivotRefreshAttempts(candidate, refreshIds, budget, {}, numericBackend);
  return attempts.status === "rejected" ? attempts : preparePivotRefreshFromAttempts(candidate, attempts, refreshIds);
}
