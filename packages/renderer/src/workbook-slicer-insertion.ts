import {getWorkbookSlicerInsertionReadModel, type WorkbookSessionSnapshot, type WorkbookInsertSlicerCommand} from "@msheet/session/runtime";
import {createWorkbookGridWindowInput} from "./workbook-grid-window";
import {createGridSuggestedObjectAnchor} from "./sheet-object-placement-view-model";
export function createWorkbookSlicerInsertionViewModel(snapshot: WorkbookSessionSnapshot, pivotId: string) {
  const read = getWorkbookSlicerInsertionReadModel(snapshot, pivotId);
  if (!read.enabled) return {fields: [], readError: read.readError};
  const {layout} = createWorkbookGridWindowInput(snapshot);
  const anchor = createGridSuggestedObjectAnchor(layout, read.objects, read.preferredCell, {width: 230, height: 260});
  const timelineAnchor = read.fields.some(field => field.timelineDefinition) ? createGridSuggestedObjectAnchor(layout, read.objects, read.preferredCell, {width: 420, height: 190}) : null;
  return {readError: null, fields: read.fields.map(field => {
    const command: WorkbookInsertSlicerCommand | null = anchor ? {kind: "session.insertSlicer", expectedRevision: read.expectedRevision, definition: {...field.definition, anchor}} : null;
    const timelineCommand: WorkbookInsertSlicerCommand | null = timelineAnchor && field.timelineDefinition ? {kind: "session.insertSlicer", expectedRevision: read.expectedRevision, definition: {...field.timelineDefinition, anchor: timelineAnchor}} : null;
    return {id: field.id, name: field.name, command, timelineCommand};
  })};
}
