import {ownData} from "@msheet/core/owned-data";
import type {WorkbookTableResizeCommand} from "@msheet/session";
import {createBoundsCornerHandleModel} from "./overlay-commands";
import {getTableResizeBoundsForSheetPoint, TABLE_RESIZE_HANDLE_SIZE, type TableResizePreview} from "./table-resize-overlay";
import {getSheetPointFromGridPoint, hitTestGridOverlay, type GridHitTestPoint} from "./grid-hit-testing";
import {hitTestGridRootScrollbar} from "./grid-root-scrollbar-model";
import type {createWorkbookGridFrame} from "./workbook-grid-frame";
type Scroll = {readonly scrollLeft: number; readonly scrollTop: number};
type Frame = ReturnType<typeof createWorkbookGridFrame>;
const validPoint = (point: GridHitTestPoint) => Number.isFinite(point.x) && Number.isFinite(point.y);

export function hitTestWorkbookTableResize(frame: Frame, point: GridHitTestPoint) {
  if (!frame.tableResize || !validPoint(point) || hitTestGridRootScrollbar({point, scrollbarModel: frame.scrollbarModel})) return false;
  const transaction = frame.frame.renderTransaction, surface = transaction.sheetSurfaceRect;
  if (point.x < surface.left || point.y < surface.top || point.x >= surface.left + surface.width || point.y >= surface.top + surface.height) return false;
  const target = createBoundsCornerHandleModel({bounds: frame.tableResize.bounds, layout: frame.frame.layout,
    renderTransaction: transaction, size: TABLE_RESIZE_HANDLE_SIZE});
  return !!target && hitTestGridOverlay({point, renderTransaction: transaction, target});
}

/** Captured semantic target plus renderer-owned geometry; no workbook mutations during drag. */
export function createWorkbookTableResize(onListenerError: (error: unknown) => void) {
  let drag: {id: number; frame: Frame} | null = null;
  let preview: TableResizePreview | null = null;
  const listeners = new Set<() => void>();
  const publish = (next: TableResizePreview | null) => {
    preview = next;
    for (const listener of [...listeners]) try {listener();} catch (error) {try {onListenerError(error);} catch { /* Reporting cannot reject the preview. */ }}
  };
  const cancel = () => {drag = null; if (preview) publish(null);};
  const reconcile = (frame: Frame) => {
    if (drag && (!frame.tableResize || frame.tableResize.tableId !== drag.frame.tableResize?.tableId
      || frame.revision !== drag.frame.revision || frame.sheetId !== drag.frame.sheetId
      || frame.frame.layout !== drag.frame.frame.layout)) cancel();
  };
  const update = (frame: Frame, point: GridHitTestPoint, viewport?: Scroll) => {
    if (!drag || !validPoint(point)) return;
    const model = drag.frame.tableResize!;
    const sheetPoint = getSheetPointFromGridPoint({point, renderTransaction: frame.frame.renderTransaction, viewport});
    const bounds = getTableResizeBoundsForSheetPoint(frame.frame.layout, model.bounds, sheetPoint.x, sheetPoint.y);
    bounds.bottomRight.row = Math.max(model.minimumEnd.row, Math.min(model.maximumEnd.row, bounds.bottomRight.row));
    bounds.bottomRight.col = Math.max(model.minimumEnd.col, Math.min(model.maximumEnd.col, bounds.bottomRight.col));
    if (preview?.bounds.bottomRight.row === bounds.bottomRight.row && preview.bounds.bottomRight.col === bounds.bottomRight.col) return;
    publish(ownData({tableId: model.tableId, bounds}));
  };
  return {
    snapshot: () => preview,
    subscribe: (listener: () => void) => {listeners.add(listener); return () => {listeners.delete(listener);};},
    reconcile, cancel,
    begin: (frame: Frame, id: number, point: GridHitTestPoint) => {
      if (!Number.isSafeInteger(id) || id < 0 || !hitTestWorkbookTableResize(frame, point)) return false;
      cancel(); drag = {id, frame}; publish(ownData({tableId: frame.tableResize!.tableId, bounds: frame.tableResize!.bounds})); return true;
    },
    move: (frame: Frame, id: number, point: GridHitTestPoint, viewport?: Scroll) => {
      reconcile(frame); if (!drag || drag.id !== id || !validPoint(point)) return false;
      update(frame, point, viewport); return true;
    },
    end: (frame: Frame, id: number, point: GridHitTestPoint, viewport?: Scroll): WorkbookTableResizeCommand | null => {
      reconcile(frame); if (!drag || drag.id !== id) return null;
      if (!validPoint(point)) {cancel(); return null;}
      update(frame, point, viewport);
      const model = drag.frame.tableResize!, end = preview?.bounds.bottomRight;
      const command = end && (end.row !== model.bounds.bottomRight.row || end.col !== model.bounds.bottomRight.col)
        ? ownData({...model.command, end}) : null;
      cancel(); return command;
    },
    cancelPointer: (id: number) => {if (drag?.id === id) cancel();},
  };
}
