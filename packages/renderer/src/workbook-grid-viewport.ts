import { resolveGridRootScrollIntoView } from "./grid-root-scroll-into-view-controller";
import type { createWorkbookGridFrame } from "./workbook-grid-frame";
import type { GridViewportState } from "./grid-viewport-state";
import { getGridRootWheelScrollDelta, type GridRootWheelScrollIntent } from "./grid-root-wheel-scroll-controller";
import { hitTestGridRootScrollbar, resolveGridRootScrollbarThumbDragScroll, type GridRootScrollbarAxisModel } from "./grid-root-scrollbar-model";
import type { GridHitTestPoint } from "./grid-hit-testing";
import { getWorkbookSelectionDragStep } from "./workbook-selection-drag";

type Frame = ReturnType<typeof createWorkbookGridFrame>;
/** Renderer-owned viewport state; hosts supply dimensions and normalized input. */
export function createWorkbookGridViewport(initial: GridViewportState, onListenerError: (error: unknown) => void) {
  const normalize = (value: number) => Number.isFinite(value) ? Math.max(0, value) : 0;
  let state = Object.freeze({width: normalize(initial.width), height: normalize(initial.height), scrollLeft: normalize(initial.scrollLeft), scrollTop: normalize(initial.scrollTop)});
  let hostViewport = state;
  let frame: Frame | null = null;
  const sheetScroll = new Map<string, {scrollLeft: number; scrollTop: number}>();
  let drag: {id: number; point: GridHitTestPoint; scrollbar: GridRootScrollbarAxisModel; start: typeof state; layout: Frame["frame"]["layout"]} | null = null;
  const listeners = new Set<() => void>();
  const publish = (next: GridViewportState) => {
    if (next.width === state.width && next.height === state.height && next.scrollLeft === state.scrollLeft && next.scrollTop === state.scrollTop) return false;
    state = Object.freeze({...next});
    for (const listener of [...listeners]) {
      try {listener();} catch (error) {try {onListenerError(error);} catch { /* Reporting cannot reject scrolling. */ }}
    }
    return true;
  };
  const scrollTo = (left: number, top: number) => publish({...state,
    scrollLeft: Math.min(normalize(left), frame?.scrollbarModel.horizontal?.maxScroll ?? 0),
    scrollTop: Math.min(normalize(top), frame?.scrollbarModel.vertical?.maxScroll ?? 0)});
  return {
    snapshot: () => state,
    dragSelection: (point: GridHitTestPoint, axis: "row" | "column" | "both", elapsedMs: number) => {
      if (!frame) return null;
      const next = getWorkbookSelectionDragStep(frame, state, point, axis, elapsedMs);
      if (!next) return null;
      const scrolling = scrollTo(next.scroll.scrollLeft, next.scroll.scrollTop);
      return {...next, scrolling};
    },
    dragTableResize: (point: GridHitTestPoint, elapsedMs: number) => {
      if (!frame) return false;
      const next = getWorkbookSelectionDragStep(frame, state, point, "both", elapsedMs);
      return !!next && scrollTo(next.scroll.scrollLeft, next.scroll.scrollTop);
    },
    subscribe: (listener: () => void) => {listeners.add(listener); return () => {listeners.delete(listener);};},
    syncViewport: (viewport: GridViewportState) => {
      drag = null;
      const nextHost = Object.freeze({width: normalize(viewport.width), height: normalize(viewport.height), scrollLeft: normalize(viewport.scrollLeft), scrollTop: normalize(viewport.scrollTop)});
      const next = {...nextHost,
        scrollLeft: nextHost.scrollLeft === hostViewport.scrollLeft ? state.scrollLeft : nextHost.scrollLeft,
        scrollTop: nextHost.scrollTop === hostViewport.scrollTop ? state.scrollTop : nextHost.scrollTop};
      hostViewport = nextHost;
      return publish(next);
    },
    reconcile: (next: Frame) => {
      const liveSheets = new Set(next.sheetIds);
      for (const id of sheetScroll.keys()) if (!liveSheets.has(id)) sheetScroll.delete(id);
      if (frame && frame.sheetId !== next.sheetId) {
        if (liveSheets.has(frame.sheetId)) sheetScroll.set(frame.sheetId, {scrollLeft: state.scrollLeft, scrollTop: state.scrollTop});
        const restored = sheetScroll.get(next.sheetId) ?? {scrollLeft: 0, scrollTop: 0};
        frame = next; drag = null;
        return scrollTo(restored.scrollLeft, restored.scrollTop);
      }
      if (drag && (drag.layout !== next.frame.layout || drag.start.width !== state.width || drag.start.height !== state.height)) drag = null;
      const editorStarted = next.editor && next.editor.id !== frame?.editor?.id;
      const reveal = frame && (editorStarted || frame.selectionFocus.row !== next.selectionFocus.row || frame.selectionFocus.col !== next.selectionFocus.col);
      const targetRect = editorStarted ? next.editor!.anchorRect : next.selectionFocusRect;
      frame = next;
      if (reveal && targetRect && (editorStarted || next.selectionFocus.axis !== "none")) {
        const transaction = next.frame.renderTransaction;
        const target = resolveGridRootScrollIntoView({chrome: {rowHeaderWidth: transaction.sheetSurfaceRect.left, columnHeaderHeight: transaction.sheetSurfaceRect.top}, freeze: transaction.freeze, currentScroll: state,
          model: {viewportWidth: state.width - (next.scrollbarModel.vertical ? next.scrollbarModel.thickness : 0),
            viewportHeight: state.height - (next.scrollbarModel.horizontal ? next.scrollbarModel.thickness : 0)}, targetRect});
        return scrollTo(!editorStarted && next.selectionFocus.axis === "row" ? state.scrollLeft : target.scrollLeft,
          !editorStarted && next.selectionFocus.axis === "column" ? state.scrollTop : target.scrollTop);
      }
      return scrollTo(state.scrollLeft, state.scrollTop);
    },
    wheel: (wheel: GridRootWheelScrollIntent) => {
      if (!frame || !Number.isFinite(wheel.deltaX) || !Number.isFinite(wheel.deltaY)) return false;
      const model = {viewportWidth: state.width, viewportHeight: state.height,
        contentWidth: frame.scrollbarModel.horizontal?.contentLength ?? state.width,
        contentHeight: frame.scrollbarModel.vertical?.contentLength ?? state.height,
        maxScrollLeft: frame.scrollbarModel.horizontal?.maxScroll ?? 0, maxScrollTop: frame.scrollbarModel.vertical?.maxScroll ?? 0};
      const delta = getGridRootWheelScrollDelta({model, wheel});
      return scrollTo(state.scrollLeft + delta.deltaLeft, state.scrollTop + delta.deltaTop);
    },
    beginScrollbarPointer: (id: number, point: GridHitTestPoint) => {
      if (!frame || !Number.isSafeInteger(id) || id < 0 || !Number.isFinite(point.x) || !Number.isFinite(point.y)) return false;
      const hit = hitTestGridRootScrollbar({point, scrollbarModel: frame.scrollbarModel});
      if (!hit) return false;
      drag = null;
      if (hit.part === "thumb") drag = {id, point: {...point}, scrollbar: {...hit.scrollbar}, start: state, layout: frame.frame.layout};
      else {
        const horizontal = hit.axis === "horizontal";
        const before = horizontal ? point.x < hit.scrollbar.thumb.left : point.y < hit.scrollbar.thumb.top;
        const amount = hit.scrollbar.viewportLength * 0.9 * (before ? -1 : 1);
        scrollTo(state.scrollLeft + (horizontal ? amount : 0), state.scrollTop + (horizontal ? 0 : amount));
      }
      return true;
    },
    moveScrollbarPointer: (id: number, point: GridHitTestPoint) => {
      if (!drag || drag.id !== id || !Number.isFinite(point.x) || !Number.isFinite(point.y)) return false;
      const delta = drag.scrollbar.axis === "horizontal" ? point.x - drag.point.x : point.y - drag.point.y;
      const next = resolveGridRootScrollbarThumbDragScroll({dragDelta: delta, scrollbar: drag.scrollbar, scroll: drag.start});
      scrollTo(next.scrollLeft, next.scrollTop); return true;
    },
    endScrollbarPointer: (id: number) => {if (!drag || drag.id !== id) return false; drag = null; return true;},
    cancelPointer: () => {drag = null;},
  };
}
