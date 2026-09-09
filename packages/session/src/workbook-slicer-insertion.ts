import {ownData} from "@msheet/core/owned-data";
import type {SlicerCreationDefinition} from "@msheet/workbook-runtime";
import type {WorkbookSessionSnapshot} from "./workbook-session";
export interface WorkbookInsertSlicerCommand {
  readonly kind: "session.insertSlicer";
  readonly expectedRevision: number;
  readonly definition: SlicerCreationDefinition;
}
function derive(snapshot: WorkbookSessionSnapshot, pivotId: string) {
  const workbook = snapshot.workbook, sheetId = snapshot.activeSheetId, sheet = workbook.sheet(sheetId);
  if (snapshot.editing || sheet.protection && !sheet.protection.permissions.editObjects) return {enabled: false as const, readError: null};
  try {
    const data = workbook.pivotEditor(pivotId);
    if (!data?.retained || data.report.sheetId !== sheetId) return {enabled: false as const, readError: null};
    const objects = workbook.objects(sheetId), names = new Set(objects.map(object => object.name));
    const zIndex = objects.reduce((maximum, object) => Math.max(maximum, object.zIndex), 0) + 1;
    if (!Number.isSafeInteger(zIndex)) return {enabled: false as const, readError: null};
    let index = 1; while (names.has(`Slicer ${index}`)) index++;
    let timelineIndex = 1; while (names.has(`Timeline ${timelineIndex}`)) timelineIndex++;
    const definition = {sheetId, name: `Slicer ${index}`, zIndex};
    return ownData({enabled: true as const, readError: null, expectedRevision: workbook.revision,
      fields: data.retained.sourceFields.map(field => ({id: field.id, name: field.name,
        definition: {...definition, slicer: {sourceId: data.source.id, fieldId: field.id, pivotTableIds: [pivotId], presentation: "list" as const}},
        timelineDefinition: field.kind === "date" || field.kind === "date-time" ? {...definition, name: `Timeline ${timelineIndex}`, slicer: {sourceId: data.source.id, fieldId: field.id, pivotTableIds: [pivotId], presentation: "timeline" as const, timelineLevel: "month" as const}} : null})),
      preferredCell: {row: data.report.anchor.row, col: Math.min(sheet.columns - 1, (data.retained.range?.end.col ?? data.report.anchor.col) + 1)}, objects});
  } catch (error) {return {enabled: false as const, readError: error instanceof Error ? error.message : String(error)};}
}
const cache = new WeakMap<WorkbookSessionSnapshot, Map<string, ReturnType<typeof derive>>>();
export function getWorkbookSlicerInsertionReadModel(snapshot: WorkbookSessionSnapshot, pivotId: string) {
  let models = cache.get(snapshot); if (!models) {models = new Map(); cache.set(snapshot, models);}
  if (!models.has(pivotId)) models.set(pivotId, derive(snapshot, pivotId));
  return models.get(pivotId)!;
}
