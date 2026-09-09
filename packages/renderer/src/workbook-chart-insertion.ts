import {getWorkbookPivotChartInsertionReadModel, getWorkbookChartInsertionReadModel, type WorkbookSessionSnapshot, type WorkbookInsertChartCommand} from "@msheet/session/runtime";
import {createWorkbookGridWindowInput} from "./workbook-grid-window";
import {createGridSuggestedObjectAnchor} from "./sheet-object-placement-view-model";
export function createWorkbookChartInsertionViewModel(snapshot: WorkbookSessionSnapshot, pivotId?: string) {
  const read = pivotId ? getWorkbookPivotChartInsertionReadModel(snapshot, pivotId) : getWorkbookChartInsertionReadModel(snapshot);
  if (!read.enabled) return {enabled: false as const, command: null, readError: read.readError};
  // Durable anchors use unzoomed worksheet units; the grid scales at rendering.
  const {layout} = createWorkbookGridWindowInput(snapshot);
  const anchor = createGridSuggestedObjectAnchor(layout, read.objects, read.preferredCell, {width: 520, height: 340});
  const command: WorkbookInsertChartCommand | null = anchor ? {kind: "session.insertChart", expectedRevision: read.expectedRevision, definition: {...read.definition, anchor}} : null;
  return {enabled: command !== null, command, readError: null};
}
