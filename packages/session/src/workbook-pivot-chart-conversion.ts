import {ownData} from "@msheet/core/owned-data";
import type {WorkbookSessionSnapshot} from "./workbook-session";
export interface WorkbookPivotChartConversionCommand {
  readonly kind: "session.convertPivotChart";
  readonly objectId: string;
  readonly sheetId: string;
  readonly expectedRevision: number;
}
/** Explicit conversion releases Pivot-managed editing while retaining the current source and presentation. */
export function prepareWorkbookPivotChartConversion(snapshot: WorkbookSessionSnapshot, command: WorkbookPivotChartConversionCommand) {
  const reject = (code: string, message: string) => ({status: "rejected" as const, code, message});
  if (snapshot.editing) return reject("editing", "Finish cell editing before converting a PivotChart.");
  const workbook = snapshot.workbook, object = workbook.object(command.objectId);
  if (object?.kind !== "chart" || !object.chart?.pivotChart || object.sheetId !== command.sheetId
    || !workbook.sheets.some(sheet => sheet.id === object.sheetId && sheet.visibility === "visible"))
    return reject("stalePivotChart", "The PivotChart is no longer available on this worksheet.");
  return ownData({status: "prepared" as const, command: {kind: "chart.update" as const, objectId: object.id,
    definition: {sheetId: object.sheetId, name: object.name, anchor: object.anchor, zIndex: object.zIndex, chart: {...object.chart, pivotChart: false}}}});
}
