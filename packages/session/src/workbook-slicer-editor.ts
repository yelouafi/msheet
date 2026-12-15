import {ownData} from "@msheet/core/owned-data";
import type {WorkbookSessionSnapshot} from "./workbook-session";
export type WorkbookSlicerEditorCommand = {
  readonly kind: "session.editSlicer";
  readonly objectId: string;
  readonly sheetId: string;
  readonly expectedRevision: number;
  readonly edit: {readonly kind: "timelineLevel"; readonly level: import("@msheet/core/types").PivotTimelineLevel} | {readonly kind: "rename"; readonly name: string} | {readonly kind: "connections"; readonly pivotIds: readonly string[]} | {readonly kind: "delete"};
};
function derive(snapshot: WorkbookSessionSnapshot, objectId: string) {
  const workbook = snapshot.workbook, object = workbook.object(objectId);
  if (object?.kind !== "slicer") return null;
  const protection = workbook.sheet(object.sheetId).protection;
  const enabled = !snapshot.editing && workbook.sheets.some(sheet => sheet.id === object.sheetId && sheet.visibility === "visible")
    && (!protection || protection.permissions.editObjects);
  const target = {kind: "session.editSlicer" as const, objectId, sheetId: object.sheetId, expectedRevision: workbook.revision};
  const reports = workbook.pivotReports().filter(report => report.sourceId === object.slicer.sourceId);
  const selected = object.slicer.pivotTableIds, filtered = object.slicer.selectedMemberKeys !== undefined;
  const connections = reports.map(report => {
    const connected = selected.includes(report.id), protection = workbook.sheet(report.sheetId).protection;
    const canChange = enabled && (!connected || selected.length > 1) && (!filtered || !protection || protection.permissions.pivotTables);
    return {id: report.id, name: report.name, sheetName: workbook.sheets.find(sheet => sheet.id === report.sheetId)?.name ?? report.sheetId, connected,
      command: canChange ? {...target, edit: {kind: "connections" as const, pivotIds: connected ? selected.filter(id => id !== report.id) : [...selected, report.id]}} : null};
  });
  const canDelete = enabled && (!filtered || reports.filter(report => selected.includes(report.id)).every(report => {
    const protection = workbook.sheet(report.sheetId).protection; return !protection || protection.permissions.pivotTables;
  }));
  return ownData({objectId, sheetId: object.sheetId, name: object.name, object, enabled,
    anchorTarget: enabled ? {kind: "session.setSlicerAnchor" as const, objectId, sheetId: object.sheetId, expectedRevision: workbook.revision} : null, target: enabled ? target : null, connections,
    deleteCommand: canDelete ? {...target, edit: {kind: "delete" as const}} : null});
}
const cache = new WeakMap<WorkbookSessionSnapshot, Map<string, ReturnType<typeof derive>>>();
export function getWorkbookSlicerEditorReadModel(snapshot: WorkbookSessionSnapshot, objectId = snapshot.selectedSheetObjectId) {
  if (!objectId) return null;
  let models = cache.get(snapshot); if (!models) {models = new Map(); cache.set(snapshot, models);}
  if (!models.has(objectId)) models.set(objectId, derive(snapshot, objectId));
  return models.get(objectId) ?? null;
}
export type WorkbookSlicerEditorReadModel = NonNullable<ReturnType<typeof getWorkbookSlicerEditorReadModel>>;
export function prepareWorkbookSlicerEditor(snapshot: WorkbookSessionSnapshot, command: WorkbookSlicerEditorCommand) {
  const reject = (code: string, message: string) => ({status: "rejected" as const, code, message});
  if (snapshot.editing) return reject("editing", "Finish cell editing before editing a slicer.");
  const model = getWorkbookSlicerEditorReadModel(snapshot, command.objectId);
  if (!model || model.sheetId !== command.sheetId) return reject("staleSlicer", "The slicer is no longer available on this worksheet.");
  if (!model.enabled) return reject("worksheetProtected", "The slicer cannot be edited.");
  const edit = command.edit;
  if (edit?.kind === "delete") return {status: "prepared" as const, command: {kind: "slicer.delete" as const, objectIds: [command.objectId]}};
  if (edit?.kind === "connections") {
    if (!Array.isArray(edit.pivotIds) || !edit.pivotIds.length || new Set(edit.pivotIds).size !== edit.pivotIds.length
      || edit.pivotIds.some(id => !model.connections.some(connection => connection.id === id)))
      return reject("invalidSlicerConnections", "Choose at least one compatible report.");
    return ownData({status: "prepared" as const, command: {kind: "slicer.setConnections" as const, objectId: command.objectId, pivotIds: edit.pivotIds}});
  }
  if (edit?.kind === "timelineLevel") {
    if (model.object.slicer.presentation !== "timeline" || !["year", "quarter", "month", "day"].includes(edit.level))
      return reject("invalidTimelineLevel", "Choose an available timeline interval.");
    const object = model.object;
    return ownData({status: "prepared" as const, command: {kind: "slicer.setPresentation" as const, objectId: object.id,
      definition: {sheetId: object.sheetId, name: object.name, anchor: object.anchor, zIndex: object.zIndex, presentation: "timeline" as const, timelineLevel: edit.level}}});
  }
  if (edit?.kind !== "rename" || typeof edit.name !== "string" || !edit.name.trim() || edit.name.trim().length > 255)
    return reject("invalidSlicerName", "Enter a slicer name between 1 and 255 characters.");
  const object = model.object;
  // The current name is a no-op: never publish the definition's normalization (an absent presentation written as
  // "list") as if it were the edit.
  if (edit.name.trim() === object.name) return {status: "unchanged" as const};
  // `slicer.setPresentation` requires a presentation; an absent one is read as "list" everywhere, so the effective
  // presentation is kept.
  return ownData({status: "prepared" as const, command: {kind: "slicer.setPresentation" as const, objectId: object.id,
    definition: {sheetId: object.sheetId, name: edit.name.trim(), anchor: object.anchor, zIndex: object.zIndex,
      ...(object.slicer.presentation === "timeline" ? {presentation: "timeline" as const, ...(object.slicer.timelineLevel ? {timelineLevel: object.slicer.timelineLevel} : {})} : {presentation: "list" as const})}}});
}

export function getWorkbookSelectedSlicerId(snapshot: WorkbookSessionSnapshot) {
  const id = snapshot.selectedSheetObjectId;
  return id && snapshot.workbook.object(id)?.kind === "slicer" ? id : null;
}
