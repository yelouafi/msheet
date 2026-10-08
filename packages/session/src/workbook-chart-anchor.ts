import {ownData} from "@msheet/core/owned-data";
import type {SheetObjectAnchor} from "@msheet/core/types";
import type {WorkbookSessionSnapshot} from "./workbook-session";
export interface WorkbookChartAnchorCommand {
  readonly kind: "session.setChartAnchor";
  readonly objectId: string;
  readonly sheetId: string;
  readonly expectedRevision: number;
  readonly anchor: SheetObjectAnchor;
}
export function prepareWorkbookChartAnchor(snapshot: WorkbookSessionSnapshot["workbook"], command: WorkbookChartAnchorCommand) {
  const object = snapshot.object(command.objectId);
  if (object?.kind !== "chart" || object.sheetId !== command.sheetId || !snapshot.sheets.some(sheet => sheet.id === object.sheetId && sheet.visibility === "visible"))
    return {status: "rejected" as const, code: "staleChart", message: "The chart is no longer available on this worksheet."};
  return ownData({status: "prepared" as const, command: {kind: "chart.update" as const, objectId: object.id,
    definition: {sheetId: object.sheetId, name: object.name, zIndex: object.zIndex, anchor: command.anchor,
      ...(object.chart ? {chart: object.chart} : {})}}});
}
