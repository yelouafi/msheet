import {ownData} from "@msheet/core/owned-data";
import {numberBackend} from "@msheet/core/numeric";
import {SpreadsheetError} from "@msheet/core/errors";
import {createPivotCellValueKey, formatPivotMemberValue} from "@msheet/pivot";
import type {WorkbookSessionSnapshot} from "./workbook-session";
import {getWorkbookPivotEditorReadModel, type WorkbookPivotEditorCommand} from "./workbook-pivot-editor";
export type WorkbookPivotItemFilterEdit = {readonly kind: "toggle"; readonly memberIndex: number}
  | {readonly kind: "members"; readonly memberIndices: readonly number[]} | {readonly kind: "all" | "none"};
type Value = NonNullable<ReturnType<WorkbookSessionSnapshot["workbook"]["pivotMembers"]>>["members"][number]["value"];
const restored = (value: Value) => value && typeof value === "object" && value.kind === "error" ? new SpreadsheetError(value.type, value.message) : value;
const equalValue = (a: Value, b: Value) => createPivotCellValueKey(restored(a), numberBackend) === createPivotCellValueKey(restored(b), numberBackend);
function derive(snapshot: WorkbookSessionSnapshot, pivotId: string, filterId: string) {
  const model = getWorkbookPivotEditorReadModel(snapshot, pivotId);
  const filter = model?.report.definition.filters.find(filter => filter.id === filterId);
  if (!model || filter?.kind !== "items") return null;
  const data = snapshot.workbook.pivotMembers(pivotId, filter.fieldId, "source");
  if (!data) return null;
  const command = (edit: WorkbookPivotItemFilterEdit): WorkbookPivotEditorCommand | null => model.enabled ? {
    kind: "session.editPivotItemFilter", pivotId, filterId, sheetId: model.sheetId, expectedRevision: model.expectedRevision, edit,
  } : null;
  const settings = snapshot.workbook.settings;
  const result = {filterId, fieldName: data.field.name, filter, enabled: model.enabled,
    target: model.enabled ? {kind: "session.editPivotItemFilter" as const, pivotId, filterId, sheetId: model.sheetId, expectedRevision: model.expectedRevision} : null,
    members: data.members.map((member, memberIndex) => {
      const value = member.value, selected = filter.items.some(item => equalValue(item, value));
      const displayValue = restored(value);
      return {key: createPivotCellValueKey(displayValue, numberBackend), value, count: member.count, selected: filter.mode === "include" ? selected : !selected,
        label: value === null ? null : formatPivotMemberValue(displayValue, numberBackend, data.field, {locale: data.locale,
          dateOrderPreference: settings.dateOrderPreference, decimalSeparator: settings.decimalSeparator, thousandsSeparator: settings.thousandsSeparator}),
        command: command({kind: "toggle", memberIndex})};
    }), allCommand: command({kind: "all"}), noneCommand: command({kind: "none"})};
  return ownData({...result, allSelected: result.members.every(item => item.selected), someSelected: result.members.some(item => item.selected)});
}
const cache = new WeakMap<WorkbookSessionSnapshot, Map<string, ReturnType<typeof derive>>>();
export function getWorkbookPivotItemFilterReadModel(snapshot: WorkbookSessionSnapshot, pivotId: string, filterId: string) {
  let models = cache.get(snapshot); if (!models) {models = new Map(); cache.set(snapshot, models);}
  const key = JSON.stringify([pivotId, filterId]);
  if (!models.has(key)) models.set(key, derive(snapshot, pivotId, filterId));
  return models.get(key) ?? null;
}
export function prepareWorkbookPivotItemFilter(snapshot: WorkbookSessionSnapshot, pivotId: string, filterId: string, edit: WorkbookPivotItemFilterEdit) {
  const model = getWorkbookPivotEditorReadModel(snapshot, pivotId), read = getWorkbookPivotItemFilterReadModel(snapshot, pivotId, filterId);
  const rejected = () => ({status: "rejected" as const, code: "invalidPivotFilter", message: "The PivotTable filter or member is unavailable."});
  if (!model || !read?.enabled || !edit || !["toggle", "all", "none", "members"].includes(edit.kind)) return rejected();
  let filter = read.filter;
  if (edit.kind === "toggle") {
    if (!Number.isSafeInteger(edit.memberIndex) || edit.memberIndex < 0 || edit.memberIndex >= read.members.length) return rejected();
    const value = read.members[edit.memberIndex]!.value;
    const found = filter.items.some(item => equalValue(item, value));
    filter = {...filter, items: found ? filter.items.filter(item => !equalValue(item, value)) : [...filter.items, value]};
  } else if (edit.kind === "members") {
    if (!Array.isArray(edit.memberIndices) || edit.memberIndices.length > read.members.length
      || edit.memberIndices.some(index => !Number.isSafeInteger(index) || index < 0 || index >= read.members.length)) return rejected();
    const selected = new Set(edit.memberIndices);
    filter = selected.size === read.members.length ? {...filter, mode: "exclude", items: []}
      : {...filter, mode: "include", items: read.members.flatMap((member, index) => selected.has(index) ? [member.value] : [])};
  } else filter = {...filter, mode: edit.kind === "all" ? "exclude" : "include", items: []};
  return {status: "prepared" as const, definition: ownData({...model.report.definition,
    filters: model.report.definition.filters.map(item => item.id === filterId ? filter : item)})};
}
