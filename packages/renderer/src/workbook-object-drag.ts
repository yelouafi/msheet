import {createWorkbookObjectResizeHandles} from "./workbook-object-resize-handles";
import {resolveGridSheetObjectDragPreviewRect, type GridSheetObjectDragPreview} from "./sheet-object-drag-view-model";
import {createGridSheetObjectAnchorFromSheetRect} from "./sheet-object-overlay-view-model";
import type {createWorkbookGridFrame} from "./workbook-grid-frame";
export function resolveWorkbookObjectDrag(frame: ReturnType<typeof createWorkbookGridFrame>, object: {
  rect: {left: number; top: number}; sheetRect: {left: number; top: number; width: number; height: number};
}, preview: GridSheetObjectDragPreview) {
  if (![preview.deltaX, preview.deltaY].every(Number.isFinite)) return null;
  const zoom = frame.zoom, original = {left: object.sheetRect.left / zoom, top: object.sheetRect.top / zoom,
    width: object.sheetRect.width / zoom, height: object.sheetRect.height / zoom};
  const next = resolveGridSheetObjectDragPreviewRect(original, {...preview, deltaX: preview.deltaX / zoom, deltaY: preview.deltaY / zoom});
  next.left = Math.max(0, Math.min(next.left, frame.frame.layout.width / zoom - 24));
  next.top = Math.max(0, Math.min(next.top, frame.frame.layout.height / zoom - 24));
  const scaled = {left: next.left * zoom, top: next.top * zoom, width: next.width * zoom, height: next.height * zoom};
  const scaledAnchor = createGridSheetObjectAnchorFromSheetRect(frame.frame.layout, scaled);
  const anchor = {...scaledAnchor, offsetX: scaledAnchor.offsetX / zoom, offsetY: scaledAnchor.offsetY / zoom,
    width: next.width, height: next.height};
  return {anchor, handles: createWorkbookObjectResizeHandles(scaled), rect: {left: object.rect.left + scaled.left - object.sheetRect.left,
    top: object.rect.top + scaled.top - object.sheetRect.top, width: scaled.width, height: scaled.height}};
}
