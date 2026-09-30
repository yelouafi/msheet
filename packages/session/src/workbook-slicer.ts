import {formatCellValue} from "./cell-display";
import {ownData} from "@msheet/core/owned-data";
import type {WorkbookSessionSnapshot} from "./workbook-session";

export interface WorkbookSlicerSelectionCommand {
  readonly kind: "session.selectSlicerMembers";
  readonly objectId: string;
  readonly sheetId: string;
  readonly expectedRevision: number;
  readonly selection: {readonly kind: "clear"} | {readonly kind: "replace"; readonly keys: readonly string[]}
    | {readonly kind: "toggle"; readonly key: string};
}

function derive(snapshot: WorkbookSessionSnapshot, objectId: string) {
  const workbook = snapshot.workbook, object = workbook.object(objectId);
  if (object?.kind !== "slicer") return null;
  const data = workbook.slicerMembers(objectId);
  if (!data) return null;
  const reports = workbook.pivotReports().filter(report => object.slicer.pivotTableIds.includes(report.id));
  const protection = workbook.sheet(object.sheetId).protection;
  const canEditObject = !snapshot.editing && workbook.sheets.some(sheet => sheet.id === object.sheetId && sheet.visibility === "visible")
    && (!protection || protection.permissions.editObjects);
  const enabled = canEditObject && reports.length === object.slicer.pivotTableIds.length && reports.every(report => {
      const protection = workbook.sheet(report.sheetId).protection;
      return !protection || protection.permissions.pivotTables;
    });
  const target = {kind: "session.selectSlicerMembers" as const, objectId, sheetId: object.sheetId, expectedRevision: workbook.revision};
  const command = (selection: WorkbookSlicerSelectionCommand["selection"]): WorkbookSlicerSelectionCommand | null => enabled ? {...target, selection} : null;
  const settings = workbook.settings;
  const feedback = snapshot.slicerCommandFeedback.find(item => item.objectId === objectId);
  return ownData({isBusy: snapshot.pendingSlicerSourceIds.includes(object.slicer.sourceId), pendingCommandCount: feedback?.pendingCommandCount ?? 0, lastError: feedback?.lastError ?? null, object, fieldName: data.fieldName, fieldKind: data.fieldKind, displayFormat: data.displayFormat,
    selectionActive: data.selectionActive, selectedCount: data.members.filter(member => member.selected).length, memberCount: data.members.length, enabled,
    anchorTarget: canEditObject ? {kind: "session.setSlicerAnchor" as const, objectId, sheetId: object.sheetId, expectedRevision: workbook.revision} : null, target: enabled ? target : null,
    members: data.members.map(member => ({...member, label: member.value === null ? null : formatCellValue(
      {input: "", value: member.value, format: data.displayFormat ? {displayFormat: data.displayFormat} : undefined},
      settings.locale, settings.dateOrderPreference, settings.decimalSeparator, settings.thousandsSeparator, settings.functionLanguage),
      selectCommand: command({kind: "replace", keys: [member.key]}), toggleCommand: command({kind: "toggle", key: member.key})})),
    clearCommand: command({kind: "clear"}), noneCommand: command({kind: "replace", keys: []})});
}
const cache = new WeakMap<WorkbookSessionSnapshot, Map<string, ReturnType<typeof derive>>>();
export function getWorkbookSlicerReadModel(snapshot: WorkbookSessionSnapshot, objectId: string) {
  let models = cache.get(snapshot);
  if (!models) {models = new Map(); cache.set(snapshot, models);}
  if (!models.has(objectId)) models.set(objectId, derive(snapshot, objectId));
  return models.get(objectId) ?? null;
}
export type WorkbookSlicerReadModel = NonNullable<ReturnType<typeof getWorkbookSlicerReadModel>>;

export function prepareWorkbookSlicerSelection(snapshot: WorkbookSessionSnapshot, command: WorkbookSlicerSelectionCommand) {
  const reject = (code: string, message: string) => ({status: "rejected" as const, code, message});
  if (snapshot.editing) return reject("editing", "Finish cell editing before filtering a slicer.");
  const model = getWorkbookSlicerReadModel(snapshot, command.objectId);
  if (!model || model.object.sheetId !== command.sheetId) return reject("staleSlicer", "The slicer is no longer available on this worksheet.");
  if (!model.enabled) return reject("protected", "The slicer cannot be edited.");
  const selection = command.selection, members = model.members;
  const invalid = () => reject("invalidSlicerSelection", "Choose available slicer members.");
  if (!selection) return invalid();
  if (selection.kind === "clear") return {status: "prepared" as const, command: {kind: "slicer.setSelection" as const, objectId: command.objectId, values: null}};
  let keys: Set<string>;
  if (selection.kind === "replace") {
    if (!Array.isArray(selection.keys) || selection.keys.some(key => !members.some(member => member.key === key))) return invalid();
    keys = new Set(selection.keys);
  } else if (selection.kind === "toggle") {
    if (!members.some(member => member.key === selection.key)) return invalid();
    keys = new Set(members.filter(member => member.selected).map(member => member.key));
    if (keys.has(selection.key)) keys.delete(selection.key); else keys.add(selection.key);
  } else return invalid();
  return ownData({status: "prepared" as const, command: {kind: "slicer.setSelection" as const, objectId: command.objectId,
    values: members.filter(member => keys.has(member.key)).map(member => member.value)}});
}
