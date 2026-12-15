import {normalizeBounds} from "@msheet/core/bounds";
import type {WorksheetFilterCriterion} from "@msheet/core/types";
import {equalData} from "./internal/equal-data";
import {readVisibleRanges} from "./read-visible-ranges";
import {filterBody} from "./features/filter-snapshot-rows";
import {ensureVisibilityCalculated} from "./ensure-visibility-calculated";
import {ownData} from "./internal/owned-data";
import type {FormulaFunctionRegistryReadView} from "@msheet/formula-language";
import {createCandidateFormatReader} from "./create-candidate-format-reader";
import {activeFilterRegions, prepareFilterVisibility} from "./features/filter-visibility";
import type {Immutable} from "./internal/owned-data";
import {createUnmeteredBudget, isolateComputation, type CalculationBudget, type CalculationLimits} from "./model/calculation-limits";
import {concreteEffectiveFormat} from "./model/resolved-format";
import type {AuthoredRangeFilter, AuthoredSheet, AuthoredTable, WorkbookState} from "./model/workbook";
import type {WorkbookFilterTarget} from "./commands";

type FilterRegion = {range: Immutable<AuthoredRangeFilter>} | {table: Immutable<AuthoredTable>};

/** Validate the exact Reapply descriptor before resolving its authored owner. */
export function resolveFilterReapplyTarget(document: Immutable<WorkbookState["document"]>, target: WorkbookFilterTarget): {
  sheet: Immutable<AuthoredSheet>; filterId: string; current?: Immutable<AuthoredRangeFilter>; table?: Immutable<AuthoredTable>;
} | undefined {
  if (!target || typeof target !== "object" || (target.kind !== "range" && target.kind !== "table")
    || typeof target.sheetId !== "string" || !Object.hasOwn(document.sheets, target.sheetId)
    || Object.keys(target).some(key => !(target.kind === "range" ? ["kind", "sheetId", "filterId"] : ["kind", "sheetId", "tableId"]).includes(key))) return;
  const sheet = document.sheets[target.sheetId];
  if (target.kind === "table") {
    const table = typeof target.tableId === "string" && Object.hasOwn(document.tables, target.tableId) ? document.tables[target.tableId] : undefined;
    return table && table.sheetId === target.sheetId ? {sheet, filterId: "default", table} : undefined;
  }
  const filterId = target.filterId === undefined ? "default" : target.filterId;
  if (typeof filterId !== "string" || !filterId.length) return;
  const current = sheet.filters && Object.hasOwn(sheet.filters, filterId) ? sheet.filters[filterId] : undefined;
  return current ? {sheet, filterId, current} : undefined;
}

/** One owner's active region, shared by classification and evaluation. */
export function resolveSnapshotRegions(region: FilterRegion, budget: CalculationBudget) {
  return activeFilterRegions({id: "table" in region ? region.table.sheetId : "",
    filters: "range" in region ? {region: region.range} : {}}, "table" in region ? [region.table] : [], budget);
}

/** Authored definitions alone decide whether Excel's new-column rule applies. */
export function classifyCriteriaChange(previous: FilterRegion | undefined, next: FilterRegion): "incremental" | "full" {
  if (!previous || ("table" in previous) !== ("table" in next)) return "full";
  const active = resolveSnapshotRegions(previous, createUnmeteredBudget());
  if (!active.length) return "full";
  if ("table" in previous && "table" in next) {
    if (previous.table.id !== next.table.id || previous.table.sheetId !== next.table.sheetId) return "full";
  } else if ("range" in previous && "range" in next) {
    if (!equalData(normalizeBounds(previous.range.range), normalizeBounds(next.range.range))
      || (previous.range.hasHeaders ?? true) !== (next.range.hasHeaders ?? true)
      || (previous.range.hasTotals ?? false) !== (next.range.hasTotals ?? false)) return "full";
  }
  const before = "range" in previous ? previous.range.criteria : previous.table.filter!.criteria;
  const after = "range" in next ? next.range.criteria : next.table.filter?.criteria ?? {};
  if (Object.entries(before).some(([col, criterion]) => !equalData(criterion, after[Number(col)]))) return "full";
  const bounds = normalizeBounds("range" in next ? next.range.range : next.table.range);
  const added = Object.keys(after).filter(col => !Object.hasOwn(before, col));
  return added.length && added.every(col => Number(col) >= bounds.topLeft.col && Number(col) <= bounds.bottomRight.col)
    ? "incremental" : "full";
}

/** Evaluate only the commanded owner using the candidate's current calculated
 * values. Formatting reads retain independent computation budgets. */
export function* prepareFilterSnapshot(state: Immutable<WorkbookState>, sheetId: string,
  region: FilterRegion,
  registry: FormulaFunctionRegistryReadView, limits: CalculationLimits, budget: CalculationBudget,
  {incremental, requireActive = false}: {
    readonly incremental?: {readonly criteria: Readonly<Record<number, Immutable<WorksheetFilterCriterion>>>; readonly hiddenRows: Readonly<Record<number, true>>};
    readonly requireActive?: boolean;
  } = {}) {
  const regions = resolveSnapshotRegions(region, budget);
  if (requireActive && !regions.length)
    return {status: "rejected" as const, code: "noActiveFilterCriteria", message: "The filter region has no active criteria."};
  const calculated = yield* ensureVisibilityCalculated(state, registry, limits, budget);
  if (calculated.status !== "prepared") return calculated;
  state = ownData(calculated.state);
  let formats: ReturnType<typeof createCandidateFormatReader> | undefined;
  const sheet = state.document.sheets[sheetId];
  const body = filterBody("range" in region ? region.range : region.table);
  const evaluation = incremental ? {...incremental, rows: readVisibleRanges({hiddenRows: sheet.hiddenRows,
    filteredRows: incremental.hiddenRows, rowGroups: sheet.rowGroups},
    [{start: {row: body.top, col: 0}, end: {row: body.bottom, col: 0}}], budget)
    .map(range => ({start: range.start.row, end: range.end.row}))} : undefined;
  const hiddenRows = prepareFilterVisibility({sheet, regions, tables: [], calculated: state.calculation.cells[sheetId] ?? null,
    generated: state.calculation.generated[sheetId], previous: {}, evaluation,
    readEffectiveFormat: (row, col) => {
      formats ??= createCandidateFormatReader(state, registry, budget, limits, true);
      return isolateComputation(budget, () => concreteEffectiveFormat(formats!.read(sheetId, {row, col})));
    }}, budget);
  return {status: "prepared" as const, state, hiddenRows};
}
