import type {GridSheetObjectDragPreview} from "./sheet-object-drag-view-model";
import type {createWorkbookGridFrame} from "./workbook-grid-frame";
import {resolveWorkbookObjectDrag} from "./workbook-object-drag";
/** Resolve from a captured frame so a later layout cannot reinterpret a gesture. */
export function resolveWorkbookChartDrag(frame: ReturnType<typeof createWorkbookGridFrame>, objectId: string, preview: GridSheetObjectDragPreview) {
  const object = frame.charts.objects.find(object => object.id === objectId);
  if (!object?.interactive || !object.deleteCommand) return null;
  const result = resolveWorkbookObjectDrag(frame, object, preview);
  if (!result) return null;
  return {...result, command: {kind: "session.setChartAnchor" as const, objectId, sheetId: frame.sheetId, expectedRevision: frame.revision, anchor: result.anchor}};
}
