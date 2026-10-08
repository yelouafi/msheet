import {ownData} from "@msheet/core/owned-data";
import type {RectBounds} from "@msheet/core/bounds";
import {resolveWorkbookAutofillTarget, type WorkbookAutofillCommand} from "@msheet/session/runtime";
import {createSelectionOverlayHitModel} from "./selection-overlay";
import {getGridCellAtPoint, hitTestGridOverlay, type GridHitTestPoint} from "./grid-hit-testing";
import {hitTestGridRootScrollbar} from "./grid-root-scrollbar-model";
import type {createWorkbookGridFrame} from "./workbook-grid-frame";
type Frame = ReturnType<typeof createWorkbookGridFrame>;
type Scroll = {readonly scrollLeft: number; readonly scrollTop: number};
export interface WorkbookAutofillPreview {readonly bounds: RectBounds; readonly command: WorkbookAutofillCommand | null}
const validPoint = (point: GridHitTestPoint) => Number.isFinite(point.x) && Number.isFinite(point.y);

export function hitTestWorkbookAutofill(frame: Frame, point: GridHitTestPoint) {
  if (!frame.autofill || !validPoint(point) || hitTestGridRootScrollbar({point, scrollbarModel: frame.scrollbarModel})) return false;
  const transaction = frame.frame.renderTransaction, surface = transaction.sheetSurfaceRect;
  if (point.x < surface.left || point.y < surface.top || point.x >= surface.left + surface.width || point.y >= surface.top + surface.height) return false;
  const corner = frame.scrollbarModel.corner;
  if (corner && point.x >= corner.left && point.y >= corner.top) return false;
  const source = frame.autofill.command.selection;
  const model = createSelectionOverlayHitModel({layout: frame.frame.layout, renderTransaction: transaction,
    selection: {activeCell: {...source.activeCell}, ranges: source.ranges.map(range => ({start: {...range.start}, end: {...range.end}}))}});
  return !!model.canAutofill && !!model.primaryFrame && !!model.fillHandleRect && hitTestGridOverlay({point,
    renderTransaction: transaction, target: {...model.primaryFrame, rect: model.fillHandleRect}});
}

/** Renderer owns pointer geometry; session owns source eligibility and the final command. */
export function createWorkbookAutofill(onListenerError: (error: unknown) => void) {
  let drag: {id: number; frame: Frame} | null = null;
  let preview: WorkbookAutofillPreview | null = null;
  const listeners = new Set<() => void>();
  const publish = (next: WorkbookAutofillPreview | null) => {
    preview = next;
    for (const listener of [...listeners]) try {listener();} catch (error) {try {onListenerError(error);} catch { /* Reporting cannot reject a preview. */ }}
  };
  const cancel = () => {drag = null; if (preview) publish(null);};
  const reconcile = (frame: Frame) => {
    if (drag && (!frame.autofill || frame.revision !== drag.frame.revision || frame.sheetId !== drag.frame.sheetId
      || frame.frame.layout !== drag.frame.frame.layout || frame.autofill.command.selection !== drag.frame.autofill?.command.selection)) cancel();
  };
  const update = (frame: Frame, point: GridHitTestPoint, viewport?: Scroll) => {
    if (!drag) return;
    const cell = getGridCellAtPoint({point, layout: frame.frame.layout, renderTransaction: frame.frame.renderTransaction, viewport, clampToGrid: true});
    const source = drag.frame.autofill!;
    const next = cell ? resolveWorkbookAutofillTarget(source, cell) : null;
    if (JSON.stringify(preview?.command?.target) === JSON.stringify(next?.command.target)) return;
    publish(next ?? ownData({bounds: source.bounds, command: null}));
  };
  return {
    snapshot: () => preview,
    subscribe: (listener: () => void) => {listeners.add(listener); return () => {listeners.delete(listener);};},
    reconcile, cancel,
    begin: (frame: Frame, id: number, point: GridHitTestPoint) => {
      if (drag || !Number.isSafeInteger(id) || id < 0 || !hitTestWorkbookAutofill(frame, point)) return false;
      drag = {id, frame}; publish(ownData({bounds: frame.autofill!.bounds, command: null})); return true;
    },
    move: (frame: Frame, id: number, point: GridHitTestPoint, viewport?: Scroll) => {
      reconcile(frame); if (!drag || drag.id !== id || !validPoint(point)) return false;
      update(frame, point, viewport); return true;
    },
    end: (frame: Frame, id: number, point: GridHitTestPoint, viewport?: Scroll): WorkbookAutofillCommand | null => {
      reconcile(frame); if (!drag || drag.id !== id) return null;
      if (!validPoint(point)) {cancel(); return null;}
      update(frame, point, viewport); const command = preview?.command ?? null; cancel(); return command;
    },
    cancelPointer: (id: number) => {if (drag?.id === id) cancel();},
  };
}
