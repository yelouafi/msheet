import {ownData} from "@msheet/core/owned-data";
import type {WorkbookSessionSnapshot} from "./workbook-session";
function derive(snapshot: WorkbookSessionSnapshot, pivotId: string) {
  const workbook = snapshot.workbook, sheetId = snapshot.activeSheetId, sheet = workbook.sheet(sheetId);
  if (snapshot.editing || sheet.protection && !sheet.protection.permissions.editObjects) return {enabled: false as const, readError: null};
  try {
    const report = workbook.pivotReports().find(report => report.id === pivotId && report.sheetId === sheetId);
    if (!report) return {enabled: false as const, readError: null};
    const objects = workbook.objects(sheetId), names = new Set(objects.map(object => object.name));
    const zIndex = objects.reduce((maximum, object) => Math.max(maximum, object.zIndex), 0) + 1;
    if (!Number.isSafeInteger(zIndex)) return {enabled: false as const, readError: null};
    let index = 1; while (names.has(`PivotChart ${index}`)) index++;
    return ownData({enabled: true as const, readError: null, expectedRevision: workbook.revision, objects,
      preferredCell: {row: report.anchor.row, col: Math.min(sheet.columns - 1, (report.range?.end.col ?? report.anchor.col) + 1)},
      definition: {sheetId, name: `PivotChart ${index}`, zIndex,
        chart: {type: "column" as const, title: report.name, pivotChart: true,
          source: {kind: "pivotTableResult" as const, pivotTableId: pivotId, orientation: "columns" as const}}}});
  } catch (error) {return {enabled: false as const, readError: error instanceof Error ? error.message : String(error)};}
}

const cache = new WeakMap<WorkbookSessionSnapshot, Map<string, ReturnType<typeof derive>>>();
export function getWorkbookPivotChartInsertionReadModel(snapshot: WorkbookSessionSnapshot, pivotId: string) {
  let models = cache.get(snapshot); if (!models) {models = new Map(); cache.set(snapshot, models);}
  if (!models.has(pivotId)) models.set(pivotId, derive(snapshot, pivotId));
  return models.get(pivotId)!;
}
