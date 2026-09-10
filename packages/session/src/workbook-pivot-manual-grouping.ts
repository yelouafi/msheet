import {ownData} from "@msheet/core/owned-data";
import {numberBackend} from "@msheet/core/numeric";
import {SpreadsheetError} from "@msheet/core/errors";
import {createPivotCellValueKey, formatPivotMemberValue, getPivotManualGroupingMemberId} from "@msheet/pivot";
import type {WorkbookSessionSnapshot} from "./workbook-session";
import {getWorkbookPivotEditorReadModel} from "./workbook-pivot-editor";
import {getWorkbookActivePivotReport, type WorkbookPivotEditorCommand} from "./workbook-pivot-editor";
import {CalculationLimitError} from "@msheet/workbook-runtime";
import {clearWorkbookPivotGroupingFeatures} from "./workbook-pivot-grouping";
export type WorkbookPivotManualGroupingEdit =
  | {readonly kind: "create"; readonly name: string; readonly fieldName: string; readonly memberIndices: readonly number[]}
  | {readonly kind: "rename"; readonly fieldName: string; readonly groups: readonly {readonly id: string; readonly name: string}[]}
  | {readonly kind: "remove"; readonly groupIds: readonly string[]};
type Value = NonNullable<ReturnType<WorkbookSessionSnapshot["workbook"]["pivotMembers"]>>["members"][number]["value"];
const restored = (value: Value) => value && typeof value === "object" && value.kind === "error" ? new SpreadsheetError(value.type, value.message) : value;
const key = (value: Value) => createPivotCellValueKey(restored(value), numberBackend);
export function getWorkbookPivotSelectedGroupingReadModel(snapshot: WorkbookSessionSnapshot) {
  if (snapshot.editing || snapshot.formatPainter) return null;
  const report = getWorkbookActivePivotReport(snapshot); if (!report) return null;
  try {
    const selected = snapshot.workbook.pivotSelectedMembers(report.id, snapshot.selection.ranges);
    if (!selected) return null;
    const editor = getWorkbookPivotEditorReadModel(snapshot, report.id); if (!editor) return null;
    const rule = editor.report.definition.manualGroupings.find(rule => `${rule.fieldId}:manual-group` === selected.fieldId);
    const model = getWorkbookPivotManualGroupingReadModel(snapshot, report.id, rule?.fieldId ?? selected.fieldId);
    if (!model) return null;
    let groupCommand: WorkbookPivotEditorCommand | null = null, ungroupCommand: WorkbookPivotEditorCommand | null = null;
    const groupIds = rule ? selected.members.map(member => getPivotManualGroupingMemberId(restored(member.value))).filter((id): id is string => !!id) : [];
    if (model.target && groupIds.length) ungroupCommand = {...model.target, edit: {kind: "remove", groupIds: [...new Set(groupIds)]}};
    const selectedKeys = new Set(selected.members.map(member => key(member.value)));
    const members = model.members.filter(member => selectedKeys.has(member.key));
    if (model.target && !groupIds.length && members.length >= model.minimumMemberCount && members.length === selectedKeys.size && members.every(member => !member.assigned)) {
      const usedNames = new Set([...model.groups.map(group => group.name), ...model.members.map(member => member.label)]);
      let index = 1; while (usedNames.has(`Group${index}`)) index++;
      groupCommand = {...model.target, edit: {kind: "create", name: `Group${index}`, fieldName: model.fieldName, memberIndices: members.map(member => member.index)}};
    }
    return ownData({groupCommand, ungroupCommand});
  } catch (error) {if (error instanceof CalculationLimitError) return null; throw error;}
}
function derive(snapshot: WorkbookSessionSnapshot, pivotId: string, fieldId: string) {
  const model = getWorkbookPivotEditorReadModel(snapshot, pivotId), definition = model?.report.definition;
  if (!model || !definition || ![...definition.rowFieldIds, ...definition.columnFieldIds].includes(fieldId)
    || definition.dateGroupings.some(rule => rule.fieldId === fieldId) || definition.numericGroupings.some(rule => rule.fieldId === fieldId)) return null;
  const data = snapshot.workbook.pivotMembers(pivotId, fieldId, "source"); if (!data) return null;
  const rule = definition.manualGroupings.find(rule => rule.fieldId === fieldId);
  const assigned = new Set(rule?.groups.flatMap(group => group.items.map(key)));
  const target = model.enabled ? {kind: "session.editPivotManualGrouping" as const, pivotId, fieldId, sheetId: model.sheetId, expectedRevision: model.expectedRevision} : null;
  const label = (value: Value) => value === null ? null : formatPivotMemberValue(restored(value), numberBackend, data.field,
    {locale: data.locale, dateOrderPreference: snapshot.workbook.settings.dateOrderPreference, decimalSeparator: snapshot.workbook.settings.decimalSeparator, thousandsSeparator: snapshot.workbook.settings.thousandsSeparator});
  return ownData({minimumMemberCount: 2, canCreate: data.members.filter(member => !assigned.has(key(member.value))).length >= 2, fieldId, fieldLabel: data.field.name, fieldName: rule?.fieldName ?? `${data.field.name} Groups`, target,
    members: data.members.map((member, index) => ({index, key: key(member.value), label: label(member.value), assigned: assigned.has(key(member.value)), value: member.value})),
    groups: rule?.groups.map(group => ({id: group.id, name: group.name, itemLabels: group.items.map(label),
      removeCommand: target ? {...target, edit: {kind: "remove" as const, groupIds: [group.id]}} : null})) ?? []});
}
const cache = new WeakMap<WorkbookSessionSnapshot, Map<string, ReturnType<typeof derive>>>();
export function getWorkbookPivotManualGroupingReadModel(snapshot: WorkbookSessionSnapshot, pivotId: string, fieldId: string) {
  let models = cache.get(snapshot); if (!models) {models = new Map(); cache.set(snapshot, models);}
  const id = JSON.stringify([pivotId, fieldId]); if (!models.has(id)) models.set(id, derive(snapshot, pivotId, fieldId));
  return models.get(id) ?? null;
}
export function prepareWorkbookPivotManualGrouping(snapshot: WorkbookSessionSnapshot, pivotId: string, fieldId: string, edit: WorkbookPivotManualGroupingEdit) {
  const reject = () => ({status: "rejected" as const, code: "invalidPivotManualGrouping", message: "Expected valid, disjoint PivotTable member groups."});
  const read = getWorkbookPivotManualGroupingReadModel(snapshot, pivotId, fieldId), model = getWorkbookPivotEditorReadModel(snapshot, pivotId);
  if (!read?.target || !model || !edit) return reject();
  const definition = model.report.definition, current = definition.manualGroupings.find(rule => rule.fieldId === fieldId);
  const validName = (name: string) => typeof name === "string" && name.trim().length > 0 && name.trim().length <= 255;
  let groups = current?.groups ?? [], fieldName = current?.fieldName ?? read.fieldName, next = definition;
  if (edit.kind === "create") {
    if (!validName(edit.name) || !validName(edit.fieldName) || !Array.isArray(edit.memberIndices) || edit.memberIndices.length < 2
      || new Set(edit.memberIndices).size !== edit.memberIndices.length) return reject();
    const members = edit.memberIndices.map(index => Number.isSafeInteger(index) && index >= 0 ? read.members[index] : undefined);
    if (members.some(member => !member || member.assigned) || groups.some(group => group.name === edit.name.trim())) return reject();
    const ids = new Set(groups.map(group => group.id)); let index = 1; while (ids.has(`${fieldId}:manual-group:${index}`)) index++;
    groups = [...groups, {id: `${fieldId}:manual-group:${index}`, name: edit.name.trim(), items: members.map(member => member!.value)}];
    fieldName = edit.fieldName.trim();
    if (!current) next = clearWorkbookPivotGroupingFeatures(model, fieldId);
  } else if (edit.kind === "rename") {
    if (!current || !validName(edit.fieldName) || !Array.isArray(edit.groups) || edit.groups.length !== groups.length
      || edit.groups.some((group, index) => !group || group.id !== groups[index]?.id || !validName(group.name))) return reject();
    groups = groups.map((group, index) => ({...group, name: edit.groups[index]!.name.trim()})); fieldName = edit.fieldName.trim();
  } else if (edit.kind === "remove") {
    if (!current || !Array.isArray(edit.groupIds) || !edit.groupIds.length || new Set(edit.groupIds).size !== edit.groupIds.length
      || edit.groupIds.some(id => !groups.some(group => group.id === id))) return reject();
    groups = groups.filter(group => !edit.groupIds.includes(group.id));
    if (!groups.length) next = clearWorkbookPivotGroupingFeatures(model, fieldId);
    else next = {...definition, measures: definition.measures.map(measure => {
      const calculation = measure.valueCalculation;
      if (calculation && "baseItem" in calculation && calculation.baseItem.kind === "item"
        && calculation.baseFieldId === `${fieldId}:manual-group` && edit.groupIds.includes(getPivotManualGroupingMemberId(restored(calculation.baseItem.value)) ?? "")) {
        const {valueCalculation: _calculation, ...rest} = measure; return rest;
      }
      return measure;
    })};
  } else return reject();
  if (new Set(groups.map(group => group.name)).size !== groups.length) return reject();
  const assigned = new Set(groups.flatMap(group => group.items.map(key)));
  if (groups.some(group => read.members.some(member => !assigned.has(member.key) && member.key === key(group.name)))) return reject();
  const membershipChanged = edit.kind !== "rename";
  return {status: "prepared" as const, definition: ownData({...next,
    manualGroupings: [...definition.manualGroupings.filter(rule => rule.fieldId !== fieldId), ...(groups.length ? [{fieldId, fieldName, groups}] : [])],
    collapsedRowMemberIds: membershipChanged && definition.rowFieldIds.includes(fieldId) ? [] : next.collapsedRowMemberIds,
    collapsedColumnMemberIds: membershipChanged && definition.columnFieldIds.includes(fieldId) ? [] : next.collapsedColumnMemberIds,
  })};
}
