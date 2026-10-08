import {ownData} from "@msheet/core/owned-data";
import {numberBackend, numericToApproxNumber, parseNumericInputWithSeparators} from "@msheet/core/numeric";
import {SpreadsheetError} from "@msheet/core/errors";
import {createPivotCellValueKey, formatPivotMemberValue} from "@msheet/pivot";
import type {PivotLabelFilterOperator, PivotValueFilterOperator} from "@msheet/core/pivot-definition";
import type {WorkbookSessionSnapshot} from "./workbook-session";
import {getWorkbookPivotEditorReadModel, type WorkbookPivotEditorCommand} from "./workbook-pivot-editor";
import {getWorkbookPivotAxisFields} from "./workbook-pivot-axis-fields";
export type WorkbookPivotAxisFilterEdit =
  | {readonly kind: "toggle"; readonly memberIndex: number}
  | {readonly kind: "members"; readonly memberIndices: readonly number[]}
  | {readonly kind: "all" | "none"}
  | {readonly kind: "clear"; readonly filterKind: "axisItems" | "label" | "value" | "rank" | "all"}
  | {readonly kind: "label"; readonly operator: PivotLabelFilterOperator; readonly value: string}
  | {readonly kind: "value"; readonly operator: PivotValueFilterOperator; readonly measureId: string; readonly value: string; readonly secondValue?: string}
  | {readonly kind: "rank"; readonly direction: "top" | "bottom"; readonly measureId: string; readonly count: string};
const labelOperators = ["equals", "notEquals", "beginsWith", "endsWith", "contains", "doesNotContain"] as const;
const valueOperators = ["equals", "notEquals", "greaterThan", "greaterThanOrEqual", "lessThan", "lessThanOrEqual", "between", "notBetween"] as const;
function derive(snapshot: WorkbookSessionSnapshot, pivotId: string, fieldId: string) {
  const model = getWorkbookPivotEditorReadModel(snapshot, pivotId);
  const field = model && getWorkbookPivotAxisFields(model).find(field => field.id === fieldId);
  if (!model || !field) return null;
  const source = snapshot.workbook.pivotMembers(pivotId, fieldId);
  if (!source) return null;
  const filters = (model.retained?.effectiveFilters ?? model.report.definition.filters).filter(filter => filter.fieldId === fieldId && filter.kind !== "items" && filter.kind !== "slicerItems");
  const itemFilter = filters.find(filter => filter.kind === "axisItems");
  const target = {kind: "session.editPivotAxisFilter" as const, pivotId, fieldId, sheetId: model.sheetId, expectedRevision: model.expectedRevision};
  const command = (edit: WorkbookPivotAxisFilterEdit): WorkbookPivotEditorCommand | null => model.enabled ? {...target, edit} : null;
  const key = (value: typeof source.members[number]["value"]) => createPivotCellValueKey(value && typeof value === "object" && value.kind === "error" ? new SpreadsheetError(value.type, value.message) : value, numberBackend);
  const selectedKeys = new Set(itemFilter?.items.map(key));
  const settings = snapshot.workbook.settings;
  const label = filters.find(filter => filter.kind === "label"), value = filters.find(filter => filter.kind === "value"), rank = filters.find(filter => filter.kind === "rank");
  const input = (value: Parameters<typeof numericToApproxNumber>[0]) => {
    const text = String(numericToApproxNumber(value));
    return settings.decimalSeparator && settings.decimalSeparator !== "." ? text.replace(".", settings.decimalSeparator) : text;
  };
  const result = {id: field.id, sourceFieldId: field.sourceFieldId, fieldName: field.label, target: model.enabled ? target : null, filters, labelOperators, valueOperators,
    label: label ? {operator: label.operator, value: label.value} : {operator: "equals" as const, value: ""},
    value: value ? {operator: value.operator, measureId: value.measureId, value: input(value.value), secondValue: value.secondValue === undefined ? "" : input(value.secondValue)}
      : {operator: "greaterThan" as const, measureId: model.measures[0]?.id ?? "", value: "", secondValue: ""},
    rank: rank ? {direction: rank.direction, measureId: rank.measureId, count: String(rank.count)} : {direction: "top" as const, measureId: model.measures[0]?.id ?? "", count: "10"},
    measures: model.measures.map(measure => ({id: measure.id, label: measure.caption})),
    members: source.members.map((member, memberIndex) => {
      const value = member.value, memberKey = key(value), displayValue = value && typeof value === "object" && value.kind === "error" ? new SpreadsheetError(value.type, value.message) : value;
      return {...member, key: memberKey, selected: itemFilter ? itemFilter.mode === "include" ? selectedKeys.has(memberKey) : !selectedKeys.has(memberKey) : true,
        label: value === null ? null : formatPivotMemberValue(displayValue, numberBackend, source.field, {locale: source.locale, dateOrderPreference: settings.dateOrderPreference,
          decimalSeparator: settings.decimalSeparator, thousandsSeparator: settings.thousandsSeparator}), command: command({kind: "toggle", memberIndex})};
    }), allCommand: command({kind: "all"}), noneCommand: command({kind: "none"}),
    clearCommands: (["axisItems", "label", "value", "rank", "all"] as const).map(filterKind => ({filterKind, command: command({kind: "clear", filterKind})})),
  };
  return ownData({...result, allSelected: result.members.every(item => item.selected), someSelected: result.members.some(item => item.selected)});
}
const cache = new WeakMap<WorkbookSessionSnapshot, Map<string, ReturnType<typeof derive>>>();
export function getWorkbookPivotAxisFilterReadModel(snapshot: WorkbookSessionSnapshot, pivotId: string, fieldId: string) {
  let models = cache.get(snapshot); if (!models) {models = new Map(); cache.set(snapshot, models);}
  const key = JSON.stringify([pivotId, fieldId]); if (!models.has(key)) models.set(key, derive(snapshot, pivotId, fieldId));
  return models.get(key) ?? null;
}
export function prepareWorkbookPivotAxisFilter(snapshot: WorkbookSessionSnapshot, pivotId: string, fieldId: string, edit: WorkbookPivotAxisFilterEdit) {
  const model = getWorkbookPivotEditorReadModel(snapshot, pivotId), read = getWorkbookPivotAxisFilterReadModel(snapshot, pivotId, fieldId);
  const rejected = () => ({status: "rejected" as const, code: "invalidPivotAxisFilter", message: "Expected a valid PivotTable axis filter."});
  if (!model || !read?.target || !edit) return rejected();
  const definition = model.report.definition, filters = [...definition.filters];
  const ids = new Set(read.filters.filter(filter => edit.kind === "clear" ? edit.filterKind === "all" || filter.kind === edit.filterKind
    : filter.kind === (["toggle", "members", "all", "none"].includes(edit.kind) ? "axisItems" : edit.kind)).map(filter => filter.id));
  if (edit.kind === "clear") {
    if (!["axisItems", "label", "value", "rank", "all"].includes(edit.filterKind)) return rejected();
    return {status: "prepared" as const, definition: ownData({...definition, filters: filters.filter(filter => !ids.has(filter.id))})};
  }
  let id = [...ids][0] ?? `${pivotId}:axis-filter:${fieldId}:${edit.kind === "toggle" || edit.kind === "members" || edit.kind === "all" || edit.kind === "none" ? "items" : edit.kind}`;
  if (!ids.size) {const base = id; let index = 1; while (filters.some(filter => filter.id === id)) id = `${base}:${index++}`;}
  let next: typeof filters[number];
  if (edit.kind === "toggle" || edit.kind === "members" || edit.kind === "all" || edit.kind === "none") {
    const current = read.filters.find(filter => filter.kind === "axisItems");
    let mode = current?.mode ?? "exclude", items = [...current?.items ?? []];
    if (edit.kind === "members") {
      if (!Array.isArray(edit.memberIndices) || edit.memberIndices.length > read.members.length
        || edit.memberIndices.some(index => !Number.isSafeInteger(index) || index < 0 || index >= read.members.length)) return rejected();
      const selected = new Set(edit.memberIndices);
      if (selected.size === read.members.length) return {status: "prepared" as const, definition: ownData({...definition, filters: filters.filter(filter => !ids.has(filter.id))})};
      mode = "include"; items = read.members.filter((_, index) => selected.has(index)).map(member => member.value);
    } else if (edit.kind === "toggle") {
      if (!Number.isSafeInteger(edit.memberIndex) || edit.memberIndex < 0 || edit.memberIndex >= read.members.length) return rejected();
      const member = read.members[edit.memberIndex]!;
      const key = (value: typeof member.value) => createPivotCellValueKey(value && typeof value === "object" && value.kind === "error" ? new SpreadsheetError(value.type, value.message) : value, numberBackend);
      items = items.some(item => key(item) === member.key) ? items.filter(item => key(item) !== member.key) : [...items, member.value];
    } else {mode = edit.kind === "all" ? "exclude" : "include"; items = [];}
    next = {id, kind: "axisItems", fieldId, mode, items};
  } else if (edit.kind === "label") {
    if (!labelOperators.includes(edit.operator) || typeof edit.value !== "string" || !edit.value.trim()) return rejected();
    next = {id, kind: "label", fieldId, operator: edit.operator, value: edit.value.trim()};
  } else if (edit.kind === "value") {
    if (!valueOperators.includes(edit.operator) || !model.measures.some(measure => measure.id === edit.measureId) || typeof edit.value !== "string") return rejected();
    const value = parseNumericInputWithSeparators(edit.value, snapshot.workbook.settings), needsSecond = edit.operator === "between" || edit.operator === "notBetween";
    const secondValue = needsSecond && typeof edit.secondValue === "string" ? parseNumericInputWithSeparators(edit.secondValue, snapshot.workbook.settings) : null;
    if (!value || needsSecond && (!secondValue || numberBackend.compare(value, secondValue) > 0)) return rejected();
    next = {id, kind: "value", fieldId, operator: edit.operator, measureId: edit.measureId, value, ...(secondValue ? {secondValue} : {})};
  } else if (edit.kind === "rank") {
    if (!["top", "bottom"].includes(edit.direction) || !model.measures.some(measure => measure.id === edit.measureId) || typeof edit.count !== "string" || !/^\d+$/.test(edit.count)) return rejected();
    const count = Number(edit.count); if (!Number.isSafeInteger(count) || count < 1 || count > 1_000) return rejected();
    next = {id, kind: "rank", fieldId, direction: edit.direction, measureId: edit.measureId, count};
  } else return rejected();
  const position = filters.findIndex(filter => ids.has(filter.id));
  const result = filters.filter(filter => !ids.has(filter.id)); result.splice(position < 0 ? result.length : position, 0, next);
  return {status: "prepared" as const, definition: ownData({...definition, filters: result})};
}
