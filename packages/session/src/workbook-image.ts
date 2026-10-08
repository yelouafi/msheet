import {ownData} from "@msheet/core/owned-data";
import type {WorkbookSessionSnapshot} from "./workbook-session";
export function getWorkbookImageReadModel(snapshot: WorkbookSessionSnapshot, objectId: string) {
  const object = snapshot.workbook.object(objectId);
  if (object?.kind !== "image") return null;
  const protection = snapshot.workbook.sheet(object.sheetId).protection;
  return ownData({object, deleteCommand: !protection || protection.permissions.editObjects
    ? {kind: "image.delete" as const, objectIds: [objectId]} : null});
}
