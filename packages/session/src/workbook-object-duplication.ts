import {ownData} from "@msheet/core/owned-data";
import type {WorkbookSessionSnapshot} from "./workbook-session";
/** Object selection, protection and stacking availability are spreadsheet state. */
/** Why Duplicate object is unavailable (no sheet object selected, an edit, protection, or a duplicate out of range); null when it is available. */
export function getWorkbookObjectDuplicationDisabledReason(snapshot: WorkbookSessionSnapshot): "noObject" | "editing" | "protected" | "unavailable" | null {
  const id = snapshot.selectedSheetObjectId, object = id ? snapshot.workbook.object(id) : null;
  if (!object) return "noObject";
  if (snapshot.editing) return "editing";
  const sheet = snapshot.workbook.sheet(object.sheetId);
  if (sheet.protection && !sheet.protection.permissions.editObjects) return "protected";
  return getWorkbookObjectDuplicationReadModel(snapshot)?.command ? null : "unavailable";
}

export function getWorkbookObjectDuplicationReadModel(snapshot: WorkbookSessionSnapshot) {
  const id = snapshot.selectedSheetObjectId, object = id ? snapshot.workbook.object(id) : null;
  if (!object) return null;
  const sheet = snapshot.workbook.sheet(object.sheetId);
  const enabled = !snapshot.editing && object.sheetId === snapshot.activeSheetId && sheet.visibility === "visible"
    && (!sheet.protection || sheet.protection.permissions.editObjects)
    && Number.isSafeInteger(object.anchor.offsetX + 24) && Number.isSafeInteger(object.anchor.offsetY + 24)
    && snapshot.workbook.objects(object.sheetId).every(item => item.zIndex < Number.MAX_SAFE_INTEGER);
  return ownData({objectId: object.id, command: enabled ? {kind: "session.duplicateObject" as const,
    objectId: object.id, expectedRevision: snapshot.workbook.revision} : null});
}
