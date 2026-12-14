import {getSerialDateParts} from "@msheet/core/temporal";
import {getCellTemporalKind} from "@msheet/formula";
import {presentCellFormat} from "@msheet/core/cell-format";
import {getWorkbookFilterValue} from "./workbook-cell-value-filter";
import { ownData } from "@msheet/core/owned-data";
import { SpreadsheetError } from "@msheet/core/errors";

import {
  getWorksheetFilterCriterionKey,
  matchesWorksheetFilterCriterion,
} from "@msheet/core/worksheet-filters";
import type { WorksheetFilterValue, WorksheetFilterCriterion, WorksheetFilterDateGroup } from "@msheet/core/types";
import { CalculationLimitError } from "@msheet/workbook-runtime";
import { formatCellDisplay } from "./cell-display";
import {
  getWorkbookFilterSource,
  type WorkbookFilterTarget,
  type WorkbookFilterCommand,
} from "./workbook-filter-source";
import type { WorkbookSessionSnapshot } from "./workbook-session";

import { buildFilterMenuCriterionFromDraft, getInitialFilterMenuDraftState, getFilterMenuConditionOperators,
  filterMenuConditionOperatorNeedsValue, inferFilterTypeFromCriterion, type FilterColumnValueType,
  type FilterMenuConditionDraft, type FilterMenuConditionRelation } from "./filter-menu";

type ValueCriterion = {type: "blank"} | {type: "equals"; value: WorksheetFilterValue};
// Keep source serials so an ungroupable selection can fall back without losing merged rows.
type ValueOption = {key: string; label: string; count: number; criterion: ValueCriterion; dateSerials?: number[]; temporalKind?: ReturnType<typeof getCellTemporalKind>; selected: boolean};

/** Sparse values from all data rows, independent of current filter visibility. */
export function getWorkbookTableFilterMenuReadModel(snapshot: WorkbookSessionSnapshot, tableId: string, columnId: string) {
  return getWorkbookFilterMenuReadModel(snapshot, {kind: "table", tableId, columnId});
}

export function getWorkbookFilterMenuReadModel(snapshot: WorkbookSessionSnapshot, target: WorkbookFilterTarget) {
  const source = getWorkbookFilterSource(snapshot, target);
  if (!source) return Object.freeze({status: "unavailable" as const});
  const {header, body, sheetId} = source;
  try {
    const workbook = snapshot.workbook;
    const options = new Map<string, ValueOption>(), settings = workbook.settings;
    const active = header.criterion;
    const valueTypes = new Set<FilterColumnValueType>();
    const selected = (criterion: ValueCriterion, temporalKind?: ReturnType<typeof getCellTemporalKind>) => {
      if (!active || !["blank", "equals", "oneOf"].includes(active.type)) return true;
      return matchesWorksheetFilterCriterion(criterion.type === "blank" ? undefined : {input: "",
        value: typeof criterion.value === "number" ? {kind: "number", value: criterion.value} : criterion.value}, active as WorksheetFilterCriterion, {temporalKind});
    };
    let blankCount = body ? body.bottomRight.row - body.topLeft.row + 1 : 0;
    if (body) {
      const range = {start: {row: body.topLeft.row, col: header.cell.col}, end: {row: body.bottomRight.row, col: header.cell.col}};
      for (const entry of workbook.nonBlankCells(sheetId, [range])) {
        const value = entry.cell.value;
        if (value === null || value === "") continue;
        blankCount--;
        const format = presentCellFormat(workbook.format(sheetId, {row: entry.row, col: entry.col}).format);
        const temporalKind = getCellTemporalKind({value, format: workbook.authoredFormat(sheetId, {row: entry.row, col: entry.col})});
        valueTypes.add(typeof value === "boolean" ? "boolean" : typeof value === "object" && value.kind === "number"
          ? temporalKind && temporalKind !== "time" ? "date" : "number" : "text");
        const criterion: ValueCriterion = {type: "equals", value: getWorkbookFilterValue(value)};
        // Dates sharing a displayed second share a choice; General serials stay separate.
        const dateKind = temporalKind === "date" || temporalKind === "date-time";
        const key = dateKind && typeof criterion.value === "number"
          ? `date-second:${Math.round(criterion.value * 86400)}`
          : getWorksheetFilterCriterionKey(criterion) + (typeof criterion.value === "number" ? `:temporal:${temporalKind ?? "none"}` : ""), existing = options.get(key);
        if (existing) {
          existing.count++;
          if (existing.dateSerials && typeof criterion.value === "number" && !existing.dateSerials.includes(criterion.value)) existing.dateSerials.push(criterion.value);
          continue;
        }
        const displayCell = {input: entry.cell.input, source: entry.cell.source, value: typeof value === "object" && value.kind === "error" ? new SpreadsheetError(value.type, value.message) : value,
          format};
        const label = formatCellDisplay(displayCell, settings.locale, settings.dateOrderPreference, settings.decimalSeparator,
          settings.thousandsSeparator, settings.functionLanguage).text || String(criterion.value);
        options.set(key, {key, label, count: 1, criterion, ...(dateKind && typeof criterion.value === "number" ? {dateSerials: [criterion.value]} : {}), temporalKind, selected: selected(criterion, temporalKind)});
      }
    }
    const collator = new Intl.Collator(settings.locale, {numeric: true, sensitivity: "base"});
    const sorted = [...options.values()].sort((a, b) => collator.compare(a.label, b.label));
    if (blankCount > 0) {
      const criterion: ValueCriterion = {type: "blank"};
      sorted.push({key: getWorksheetFilterCriterionKey(criterion), label: "", count: blankCount, criterion, selected: selected(criterion)});
    }
    const homogeneousType = valueTypes.size === 1 ? [...valueTypes][0] : null;
    const numericOnly = valueTypes.size > 0 && [...valueTypes].every(type => type === "date" || type === "number");
    const columnValueType = homogeneousType && homogeneousType !== "text" ? homogeneousType
      : inferFilterTypeFromCriterion(active as WorksheetFilterCriterion | undefined) ?? (numericOnly ? "number" : "text");
    const initial = getInitialFilterMenuDraftState(sorted, [], columnValueType, settings.locale,
      settings.dateOrderPreference, active as WorksheetFilterCriterion | undefined, settings.decimalSeparator);
    return ownData({status: "available" as const, header, options: sorted, columnValueType,
      conditionContext: {locale: settings.locale, dateOrderPreference: settings.dateOrderPreference,
        decimalSeparator: settings.decimalSeparator, thousandsSeparator: settings.thousandsSeparator},
      conditions: {initialMode: initial.mode === "conditions" ? "conditions" as const : "values" as const,
        firstCondition: initial.firstCondition, secondCondition: initial.secondCondition, relation: initial.relation,
        operators: getFilterMenuConditionOperators(columnValueType).map(operator => ({operator, needsValue: filterMenuConditionOperatorNeedsValue(operator)}))}});
  } catch (error) {
    if (error instanceof CalculationLimitError) return Object.freeze({status: "calculationLimit" as const});
    throw error;
  }
}

/** User selections become a complete semantic command; unknown keys never clear a filter. */
export function createWorkbookTableFilterSelectionCommand(model: ReturnType<typeof getWorkbookTableFilterMenuReadModel>, keys: readonly string[]): WorkbookFilterCommand | null {
  if (model.status !== "available" || !model.header.filterEnabled) return null;
  const selected = new Set(keys);
  if ([...selected].some(key => !model.options.some(option => option.key === key))) return null;
  const active = model.header.criterion;
  if (active?.type === "oneOf" && active.dateGroups && model.options.every(option => option.selected === selected.has(option.key)))
    return ownData({...model.header.clearCommand, criterion: active});
  const options = model.options.filter(option => selected.has(option.key));
  if (options.length === model.options.length) return ownData({...model.header.clearCommand, criterion: null});
  const values: WorksheetFilterValue[] = [], dateGroups: WorksheetFilterDateGroup[] = [];
  const groupKeys = new Set<string>();
  const dateOptions = model.options.filter(option => option.temporalKind === "date" || option.temporalKind === "date-time");
  const partsByKey = new Map<string, ReturnType<typeof getSerialDateParts>>();
  const days = new Map<string, {total: number; selected: number}>();
  let ungroupableSelected = false;
  for (const option of dateOptions) {
    const value = option.criterion.type === "equals" ? option.criterion.value : null;
    const parts = typeof value === "number" && value >= 0 && value < 2958466 ? getSerialDateParts(value) : null;
    if (!parts || parts.day === 0 || parts.year > 9999) {
      if (selected.has(option.key)) ungroupableSelected = true;
      continue;
    }
    partsByKey.set(option.key, parts);
    const dayKey = `${parts.year}-${parts.month}-${parts.day}`;
    const day = days.get(dayKey) ?? {total: 0, selected: 0};
    day.total++;
    if (selected.has(option.key)) day.selected++;
    days.set(dayKey, day);
  }
  for (const option of options) {
    if (option.criterion.type !== "equals") continue;
    const parts = partsByKey.get(option.key);
    if (parts && !ungroupableSelected) {
      const {year, month, day, hours24: hour, minutes: minute, seconds: second} = parts;
      const counts = days.get(`${year}-${month}-${day}`)!;
      const group: WorksheetFilterDateGroup = counts.selected === counts.total
        ? {grouping: "day", year, month, day}
        : {grouping: "second", year, month, day, hour, minute, second};
      const key = JSON.stringify(group);
      if (!groupKeys.has(key)) {groupKeys.add(key); dateGroups.push(group);}
    } else values.push(...(option.dateSerials ?? [option.criterion.value]));
  }
  const hasDateOptions = model.options.some(option => option.temporalKind === "date" || option.temporalKind === "date-time");
  const criterion: WorksheetFilterCriterion = options.length === 1 && !hasDateOptions && !(active?.type === "oneOf" && active.dateGroups) ? options[0].criterion : {type: "oneOf",
      values, includeBlank: options.some(option => option.criterion.type === "blank"),
      ...(dateGroups.length ? {dateGroups} : {})};
  return ownData({...model.header.clearCommand, criterion});
}

/** Parse condition drafts using the captured workbook's spreadsheet settings. */
export function createWorkbookTableFilterConditionCommand(model: ReturnType<typeof getWorkbookTableFilterMenuReadModel>,
  draft: {firstCondition: FilterMenuConditionDraft; secondCondition: FilterMenuConditionDraft; relation: FilterMenuConditionRelation}): WorkbookFilterCommand | null {
  if (model.status !== "available" || !model.header.filterEnabled) return null;
  const valid = (condition: FilterMenuConditionDraft) => condition.operator === "chooseOne"
    || model.conditions.operators.some(option => option.operator === condition.operator);
  if (!valid(draft.firstCondition) || !valid(draft.secondCondition)
    || !["and", "or"].includes(draft.relation) || draft.firstCondition.operator === "chooseOne") return null;
  const context = model.conditionContext;
  const criterion = buildFilterMenuCriterionFromDraft({...draft, mode: "conditions", selectedKeys: new Set(), selectedFilterColorKey: ""},
    model.options.map(option => ({...option, criterion: {...option.criterion}})), [], model.columnValueType,
    context.locale, context.dateOrderPreference, context.decimalSeparator, context.thousandsSeparator);
  return criterion ? ownData({...model.header.clearCommand, criterion}) : null;
}
