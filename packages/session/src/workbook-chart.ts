import {ownData} from "@msheet/core/owned-data";
import type {WorkbookSessionSnapshot} from "./workbook-session";
import {getWorkbookChartValueDisplayFormat} from "./chart-value-format";

type Workbook = WorkbookSessionSnapshot["workbook"];
function derive(workbook: Workbook, objectId: string) {
  const object = workbook.object(objectId);
  if (object?.kind !== "chart") return null;
  const protection = workbook.sheet(object.sheetId).protection;
  const deleteCommand = !protection || protection.permissions.editObjects ? {kind: "chart.delete" as const, objectIds: [objectId]} : null;
  try {
    const data = workbook.chartData(objectId);
    const valueDisplayFormat = getWorkbookChartValueDisplayFormat({chartData: () => data, format: workbook.format}, objectId);
    return ownData({object, data, valueDisplayFormat, readError: null, deleteCommand});
  } catch (error) {
    return ownData({object, data: null, valueDisplayFormat: null, readError: error instanceof Error ? error.message : String(error), deleteCommand});
  }
}
const cache = new WeakMap<Workbook, Map<string, ReturnType<typeof derive>>>();
/** Resolve semantic chart data once per workbook version, only when requested. */
export function getWorkbookChartReadModel(snapshot: WorkbookSessionSnapshot, objectId: string) {
  let models = cache.get(snapshot.workbook);
  if (!models) {models = new Map(); cache.set(snapshot.workbook, models);}
  if (!models.has(objectId)) models.set(objectId, derive(snapshot.workbook, objectId));
  return models.get(objectId)!;
}
export type WorkbookChartReadModel = NonNullable<ReturnType<typeof getWorkbookChartReadModel>>;
