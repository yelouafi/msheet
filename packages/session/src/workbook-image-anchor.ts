import {ownData} from "@msheet/core/owned-data";
import type {SheetObjectAnchor} from "@msheet/core/types";
import type {WorkbookSessionSnapshot} from "./workbook-session";
export interface WorkbookImageAnchorCommand {
  readonly kind: "session.setImageAnchor";
  readonly objectId: string;
  readonly sheetId: string;
  readonly expectedRevision: number;
  readonly anchor: SheetObjectAnchor;
}
export function prepareWorkbookImageAnchor(snapshot: WorkbookSessionSnapshot["workbook"], command: WorkbookImageAnchorCommand) {
  const object = snapshot.object(command.objectId);
  if (object?.kind !== "image" || object.sheetId !== command.sheetId || !snapshot.sheets.some(sheet => sheet.id === object.sheetId && sheet.visibility === "visible"))
    return {status: "rejected" as const, code: "staleImage", message: "The image is no longer available on this worksheet."};
  return ownData({status: "prepared" as const, command: {kind: "image.update" as const, objectId: object.id,
    definition: {sheetId: object.sheetId, name: object.name, zIndex: object.zIndex, anchor: command.anchor,
      image: object.image}}});
}
