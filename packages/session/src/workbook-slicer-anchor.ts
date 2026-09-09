import {ownData} from "@msheet/core/owned-data";
import type {SheetObjectAnchor} from "@msheet/core/types";
import type {WorkbookSessionSnapshot} from "./workbook-session";
export interface WorkbookSlicerAnchorCommand {
  readonly kind: "session.setSlicerAnchor";
  readonly objectId: string;
  readonly sheetId: string;
  readonly expectedRevision: number;
  readonly anchor: SheetObjectAnchor;
}
export function prepareWorkbookSlicerAnchor(snapshot: WorkbookSessionSnapshot["workbook"], command: WorkbookSlicerAnchorCommand) {
  const object = snapshot.object(command.objectId);
  if (object?.kind !== "slicer" || object.sheetId !== command.sheetId || !snapshot.sheets.some(sheet => sheet.id === object.sheetId && sheet.visibility === "visible"))
    return {status: "rejected" as const, code: "staleSlicer", message: "The slicer is no longer available on this worksheet."};
  return ownData({status: "prepared" as const, command: {kind: "slicer.setPresentation" as const, objectId: object.id,
    definition: {sheetId: object.sheetId, name: object.name, zIndex: object.zIndex, anchor: command.anchor,
      ...(object.slicer.presentation === "timeline" ? {presentation: "timeline" as const, ...(object.slicer.timelineLevel ? {timelineLevel: object.slicer.timelineLevel} : {})} : {presentation: "list" as const})}}});
}
