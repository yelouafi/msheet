import {preparePivotName} from "./features/pivot-name";
import {runPivotCalculationPlan, type PivotCalculationPlan} from "./internal/pivot-calculation-plan";
import { prepareNameGridGrowth } from "./features/name-grid-growth";
import { createPivotGeneratedRegion } from "@msheet/pivot";
import type { FormulaFunctionRegistryReadView } from "@msheet/formula-language";
import type { WorkbookCommand } from "./commands";
import { preparePivotPlacement } from "./features/pivot-placement";
import { ownData, type Immutable } from "./internal/owned-data";
import type { Preparation } from "./internal/command-coordinator";
import type { WorkbookState } from "./model/workbook";
import type { CalculationBudget, CalculationLimits } from "./model/calculation-limits";
import {planCalculatedState} from "./prepare-calculated-state";

/** Relocate captured reports without recomputing their source. All final sibling
 * extents are validated together, so swaps never require a temporary overwrite. */
export function *planPivotMovement(candidate: Immutable<WorkbookState>, command: Immutable<Extract<WorkbookCommand, {kind: "pivot.setPlacements"}>>,
  registry: FormulaFunctionRegistryReadView, limits: CalculationLimits, now: Date, budget: CalculationBudget): PivotCalculationPlan<Preparation<WorkbookState>> {
  if (!Array.isArray(command.updates) || command.updates.some(update => !update || typeof update.pivotId !== "string" || typeof update.sheetId !== "string"
    || !update.anchor || ![update.anchor.row, update.anchor.col].every(value => Number.isSafeInteger(value) && value >= 0 && value < Number.MAX_SAFE_INTEGER))
    || new Set(command.updates.map(update => update.pivotId)).size !== command.updates.length)
    return {status: "rejected", code: "invalidPivotPlacements", message: "Expected unique PivotTable placements with valid coordinates."};
  const document = candidate.document, pivots = {...document.pivotTables}, changed: string[] = [];
  for (const {pivotId, sheetId, anchor} of command.updates) {
    if (!Object.hasOwn(pivots, pivotId)) return {status: "rejected", code: "missingPivot", message: "The PivotTable does not exist."};
    if (!Object.hasOwn(document.sheets, sheetId)) return {status: "rejected", code: "missingDestinationSheet", message: "The destination sheet does not exist."};
    const pivot = pivots[pivotId];
    if (pivot.sheetId === sheetId && pivot.anchor.row === anchor.row && pivot.anchor.col === anchor.col) continue;
    if (!candidate.calculation.pivots[pivotId]) return {status: "rejected", code: "missingPivotResult", message: "The PivotTable has no captured result to move."};
    pivots[pivotId] = ownData({...pivot, sheetId, anchor}); changed.push(pivotId);
  }
  if (!changed.length) return {status: "unchanged"};
  // Validate final destinations together so multi-report swaps remain atomic.
  for (const id of changed) {
    const pivot = pivots[id];
    const named = preparePivotName(pivot.name, pivot.sheetId, Object.values(pivots).filter(other => other.id !== id));
    if (named.status === "rejected") return named;
  }
  const regions = Object.values(pivots).flatMap(pivot => {
    const layout = candidate.calculation.pivots[pivot.id]?.layout;
    return layout?.width && layout.height ? [{id: pivot.id, ...createPivotGeneratedRegion(pivot.sheetId, pivot.anchor, layout)}] : [];
  });
  const sheets = {...document.sheets};
  for (const id of changed) {
    const pivot = pivots[id], source = document.pivotSources[pivot.sourceId];
    if (!source) return {status: "rejected", code: "missingPivotSource", message: "The Pivot source does not exist."};
    const sourceRegion = source.kind === "range" ? {id: source.id, sheetId: source.sheetId, range: source.range} : source.kind === "region" ? (source.dataRange ? {id: source.id, sheetId: source.sheetId, range: source.dataRange} : null) : document.tables[source.tableId];
    if (!sourceRegion && source.kind === "table") return {status: "rejected", code: "missingTable", message: "The Pivot source table does not exist."};
    const placed = preparePivotPlacement({pivotId: id, sheetId: pivot.sheetId, anchor: pivot.anchor,
      layout: candidate.calculation.pivots[id].layout, sheet: document.sheets[pivot.sheetId],
      calculatedCells: candidate.calculation.cells[pivot.sheetId] ?? null, source: sourceRegion,
      tables: Object.values(document.tables), pivots: regions});
    if (placed.status === "rejected") return placed;
    const sheet = sheets[pivot.sheetId];
    if (placed.gridRows > sheet.gridRows || placed.gridCols > sheet.gridCols)
      sheets[pivot.sheetId] = ownData({...sheet, gridRows: Math.max(sheet.gridRows, placed.gridRows), gridCols: Math.max(sheet.gridCols, placed.gridCols)});
  }
  const namedRanges = prepareNameGridGrowth(candidate.document.namedRanges, candidate.document.sheets, sheets, budget);
  return (yield* planCalculatedState(ownData({...candidate, document: {...document, sheets, namedRanges, pivotTables: pivots}}), {}, registry, limits, now, budget, true, {pivotDataChanged: true}));
}

export function preparePivotMovement(...args: Parameters<typeof planPivotMovement>): Preparation<WorkbookState> {
  return runPivotCalculationPlan(planPivotMovement(...args));
}
