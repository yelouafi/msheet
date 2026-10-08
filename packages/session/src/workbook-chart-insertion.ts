import {ownData} from "@msheet/core/owned-data";
import {normalizeBounds} from "@msheet/core/bounds";
import type {ChartDefinition} from "@msheet/workbook-runtime";
import type {WorkbookSessionSnapshot} from "./workbook-session";
export interface WorkbookInsertChartCommand {
  readonly kind: "session.insertChart";
  readonly expectedRevision: number;
  readonly definition: ChartDefinition;
}
function derive(snapshot: WorkbookSessionSnapshot) {
  const workbook = snapshot.workbook, sheetId = snapshot.activeSheetId, sheet = workbook.sheet(sheetId);
  if (snapshot.editing || snapshot.selection.ranges.length !== 1 || sheet.protection && !sheet.protection.permissions.editObjects)
    return {enabled: false as const, readError: null};
  try {
    let bounds = normalizeBounds(snapshot.selection.ranges[0]);
    const single = () => bounds.topLeft.row === bounds.bottomRight.row && bounds.topLeft.col === bounds.bottomRight.col;
    if (single()) bounds = normalizeBounds(workbook.currentRegion(sheetId, bounds.topLeft) ?? snapshot.selection.ranges[0]);
    const range = {start: bounds.topLeft, end: bounds.bottomRight};
    const orientation = bounds.bottomRight.row - bounds.topLeft.row >= bounds.bottomRight.col - bounds.topLeft.col ? "columns" as const : "rows" as const;
    const source = single() ? undefined : {...(workbook.pivotResultForRange(sheetId, range) ?? {kind: "range" as const, sheetId, range}), orientation};
    const objects = workbook.objects(sheetId), names = new Set(objects.map(object => object.name));
    const zIndex = objects.reduce((maximum, object) => Math.max(maximum, object.zIndex), 0) + 1;
    if (!Number.isSafeInteger(zIndex)) return {enabled: false as const, readError: null};
    let index = 1; while (names.has(`Chart ${index}`)) index++;
    const definition = {sheetId, name: `Chart ${index}`, zIndex,
      chart: {type: "column" as const, ...(source ? {source} : {})}};
    return ownData({enabled: true as const, readError: null, expectedRevision: workbook.revision, definition,
      preferredCell: {row: bounds.topLeft.row, col: Math.min(sheet.columns - 1, bounds.bottomRight.col + 1)}, objects});
  } catch (error) {return {enabled: false as const, readError: error instanceof Error ? error.message : String(error)};}
}
const cache = new WeakMap<WorkbookSessionSnapshot, ReturnType<typeof derive>>();
export function getWorkbookChartInsertionReadModel(snapshot: WorkbookSessionSnapshot) {
  if (!cache.has(snapshot)) cache.set(snapshot, derive(snapshot));
  return cache.get(snapshot)!;
}
