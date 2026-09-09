import type {WorkbookContextMenuTarget} from "@msheet/session";
import {getSheetOverlayPane} from "./transaction";
import {hitTestWorkbookGridCell, hitTestWorkbookGridHeader, type createWorkbookGridFrame} from "./workbook-grid-frame";
type Frame = ReturnType<typeof createWorkbookGridFrame>;
type Point = {readonly x: number; readonly y: number};
export function getWorkbookContextMenuTarget(frame: Frame, point: Point | null) {
  if (point) {
    const header = hitTestWorkbookGridHeader(frame, point), cell = header ? null : hitTestWorkbookGridCell(frame, point);
    const target: WorkbookContextMenuTarget | null = header ?? (cell ? {kind: "cell", ...cell} : null);
    return target ? {sheetId: frame.sheetId, target, anchor: {...point}} : null;
  }
  const rect = frame.selectionFocusRect, transaction = frame.frame.renderTransaction;
  const pane = rect && getSheetOverlayPane(transaction, rect);
  const anchor = rect && pane ? {x: rect.left - pane.sheetViewport.left + pane.viewportRect.left,
    y: rect.top + rect.height - pane.sheetViewport.top + pane.viewportRect.top}
    : {x: transaction.sheetSurfaceRect.left, y: transaction.sheetSurfaceRect.top};
  return {sheetId: frame.sheetId, target: {kind: "selection" as const}, anchor};
}
export function getWorkbookContextMenuPlacement(frame: Frame, anchor: Point, measured?: {width: number; height: number}) {
  const viewport = frame.frame.renderTransaction.viewport;
  const maxHeight = Math.max(0, viewport.height - 8), width = Math.min(240, Math.max(0, viewport.width - 8));
  const height = Math.min(measured?.height ?? 400, maxHeight), actualWidth = Math.min(measured?.width ?? width, width);
  return {left: Math.max(4, Math.min(anchor.x, viewport.width - actualWidth - 4)),
    top: Math.max(4, Math.min(anchor.y, viewport.height - height - 4)), width, maxHeight};
}
