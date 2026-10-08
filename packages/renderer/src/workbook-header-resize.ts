import type { WorkbookSessionCommand } from "@msheet/session";
import { MIN_ROW_HEIGHT } from "@msheet/core/spreadsheet-defaults";
import { hitTestGridHeader } from "./header-hit-testing";
import { hitTestGridRootScrollbar } from "./grid-root-scrollbar-model";
import type { createWorkbookGridFrame } from "./workbook-grid-frame";
import type { GridHitTestPoint } from "./grid-hit-testing";

type Frame = ReturnType<typeof createWorkbookGridFrame>;
type Preview = Readonly<{cursor: "col-resize" | "row-resize"; size: number;
  badge: Readonly<{text: string; left: number; top: number; width: number; height: number}>;
  line: Readonly<{left: number; top: number; width: number; height: number}>}>;

export function getWorkbookHeaderResizeTarget(frame: Frame, point: GridHitTestPoint) {
  if (!frame.canResize || !Number.isFinite(point.x) || !Number.isFinite(point.y)
    || hitTestGridRootScrollbar({point, scrollbarModel: frame.scrollbarModel})) return null;
  const hit = hitTestGridHeader({layout: frame.frame.layout, renderTransaction: frame.frame.renderTransaction, point});
  if (!hit || hit.kind === "corner" || (hit.kind === "column" ? hit.resizeCol : hit.resizeRow) === null) return null;
  return hit;
}

export function getWorkbookHeaderResizeCursor(frame: Frame, point: GridHitTestPoint | null) {
  const hit = point && getWorkbookHeaderResizeTarget(frame, point);
  return !hit ? undefined : hit.kind === "column" ? "col-resize" as const : "row-resize" as const;
}

/** Captures resize geometry, previews without mutations, and emits one command. */
export function createWorkbookHeaderResize(onListenerError: (error: unknown) => void) {
  let drag: {id: number; frame: Frame; axis: "row" | "column"; index: number;
    start: number; original: number; boundary: number} | null = null;
  let preview: Preview | null = null;
  const listeners = new Set<() => void>();
  const publish = (value: Preview | null) => {
    if (preview === value) return;
    preview = value;
    for (const listener of [...listeners]) {
      try {listener();} catch (error) {try {onListenerError(error);} catch { /* Reporting cannot reject a preview. */ }}
    }
  };
  const cancel = () => {drag = null; publish(null);};
  const validPoint = (point: GridHitTestPoint) => Number.isFinite(point.x) && Number.isFinite(point.y);
  const reconcile = (frame: Frame) => {
    if (!drag) return;
    const before = drag.frame.frame.renderTransaction.viewport, next = frame.frame.renderTransaction.viewport;
    if (!frame.canResize || drag.frame.sheetId !== frame.sheetId || drag.frame.frame.layout !== frame.frame.layout
      || drag.frame.resizeSelection !== frame.resizeSelection || drag.frame.revision !== frame.revision
      || before.scrollLeft !== next.scrollLeft || before.scrollTop !== next.scrollTop
      || before.width !== next.width || before.height !== next.height) cancel();
  };
  const update = (point: GridHitTestPoint) => {
    if (!drag || !validPoint(point)) return;
    const horizontal = drag.axis === "column", frame = drag.frame;
    const delta = (horizontal ? point.x : point.y) - drag.start;
    const size = Math.max(horizontal ? 30 : MIN_ROW_HEIGHT, Math.min(Number.MAX_SAFE_INTEGER, drag.original + Math.round(delta / frame.zoom)));
    if (preview?.size === size) return;
    const boundary = drag.boundary + (size - drag.original) * frame.zoom;
    const viewport = frame.frame.renderTransaction.viewport;
    const line = horizontal ? {left: Math.max(0, Math.min(viewport.width, boundary)), top: 0,
      width: boundary >= 0 && boundary < viewport.width ? 1 : 0, height: viewport.height}
      : {left: 0, top: Math.max(0, Math.min(viewport.height, boundary)), width: viewport.width,
        height: boundary >= 0 && boundary < viewport.height ? 1 : 0};
    const text = `${size}px`, width = Math.min(viewport.width, Math.ceil(text.length * 8 + 12)), height = Math.min(viewport.height, 24);
    const badge = Object.freeze({text, width, height,
      left: Math.max(0, Math.min(viewport.width - width, horizontal ? boundary + 8 : 56)),
      top: Math.max(0, Math.min(viewport.height - height, horizontal ? 28 : boundary + 8))});
    publish(Object.freeze({badge, cursor: horizontal ? "col-resize" : "row-resize", size, line: Object.freeze(line)}));
  };
  return {
    snapshot: () => preview,
    subscribe: (listener: () => void) => {listeners.add(listener); return () => {listeners.delete(listener);};},
    reconcile,
    cancel,
    begin: (frame: Frame, id: number, point: GridHitTestPoint) => {
      if (!Number.isSafeInteger(id) || id < 0) return false;
      const hit = getWorkbookHeaderResizeTarget(frame, point);
      if (!hit) return false;
      const axis = hit.kind, index = hit.kind === "column" ? hit.resizeCol : hit.resizeRow;
      if (index === null) return false;
      const pixels = hit.kind === "column" ? hit.resizeWidth : hit.resizeHeight;
      const panes = axis === "column" ? frame.frame.renderTransaction.columnHeaderPanes : frame.frame.renderTransaction.rowHeaderPanes;
      const pane = panes.find(pane => point.x >= pane.viewportRect.left && point.x < pane.viewportRect.left + pane.viewportRect.width
        && point.y >= pane.viewportRect.top && point.y < pane.viewportRect.top + pane.viewportRect.height)!;
      const boundaries = axis === "column" ? frame.frame.layout.columnBoundaries : frame.frame.layout.rowBoundaries;
      const boundary = boundaries[index + 1] - pane.sheetOffset + (axis === "column" ? pane.viewportRect.left : pane.viewportRect.top);
      cancel();
      drag = {id, frame, axis, index, original: pixels / frame.zoom, start: axis === "column" ? point.x : point.y, boundary};
      update(point); return true;
    },
    move: (frame: Frame, id: number, point: GridHitTestPoint) => {
      reconcile(frame);
      if (!drag || drag.id !== id || !validPoint(point)) return false;
      update(point); return true;
    },
    end: (frame: Frame, id: number): WorkbookSessionCommand | null => {
      reconcile(frame);
      if (!drag || drag.id !== id) return null;
      const bands = drag.frame.headerResize[drag.axis], draggedIndex = drag.index;
      const targets = bands.some(band => draggedIndex >= band.start && draggedIndex <= band.end)
        ? bands : [{start: drag.index, end: drag.index}];
      const writes: {index: number; size: number}[] = [];
      if (preview && preview.size !== drag.original) for (const band of targets)
        for (let index = band.start; index <= band.end; index++) writes.push({index, size: preview.size});
      const command: WorkbookSessionCommand | null = preview && preview.size !== drag.original
        ? {kind: "sheet.setDimensions", sheetId: drag.frame.sheetId, axis: drag.axis, writes} : null;
      cancel(); return command;
    },
    cancelPointer: (id: number) => {if (drag?.id === id) cancel();},
  };
}
