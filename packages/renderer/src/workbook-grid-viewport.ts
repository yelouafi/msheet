import { resolveGridRootScrollIntoView } from "./grid-root-scroll-into-view-controller";
import { createWorkbookGridFrame } from "./workbook-grid-frame";
import type { GridViewportState } from "./grid-viewport-state";
import { getGridRootWheelScrollDelta, type GridRootWheelScrollIntent } from "./grid-root-wheel-scroll-controller";
import { hitTestGridRootScrollbar, resolveGridRootScrollbarThumbDragScroll, type GridRootScrollbarAxisModel } from "./grid-root-scrollbar-model";
import type { GridHitTestPoint } from "./grid-hit-testing";
import { getWorkbookSelectionDragStep } from "./workbook-selection-drag";

import {getGridSplitPaneAtPoint, getGridSplitPaneAxisPeers, type GridSplitPaneId, type GridSplitPaneScrollPositions} from "./split-pane-view-model";
import {ownData} from "@msheet/core/owned-data";
import {readWorkbookGridPositions, type WorkbookGridPositions, type WorkbookGridSheetPosition} from "./workbook-grid-position";
type PaneState = {key: number; activePaneId: GridSplitPaneId; scrolls: GridSplitPaneScrollPositions};
type Frame = ReturnType<typeof createWorkbookGridFrame>;
/** Renderer-owned viewport state; hosts supply dimensions and normalized input. */
export function createWorkbookGridViewport(initial: GridViewportState, onListenerError: (error: unknown) => void, initialPositions?: unknown) {
  const normalize = (value: number) => Number.isFinite(value) ? Math.max(0, value) : 0;
  let state = Object.freeze({width: normalize(initial.width), height: normalize(initial.height), scrollLeft: normalize(initial.scrollLeft), scrollTop: normalize(initial.scrollTop)});
  let hostViewport = state;
  let frame: Frame | null = null;
  let unmeasured: Frame | null = null;
  let unmeasuredReveal = false;
  let pendingReveal = state.scrollLeft === 0 && state.scrollTop === 0;
  const paneStates = new Map<string, PaneState>();
  const preparedPanes = new WeakMap<Frame, PaneState | null>();
  const activePane = () => {
    const split = frame?.frame.renderTransaction.splitPane;
    return split?.enabled ? frame!.frame.renderTransaction.cellPanes.find(pane =>
      pane.splitPaneId === (paneStates.get(frame!.sheetId)?.activePaneId ?? split.activePaneId)) : undefined;
  };
  const sheetScroll = new Map<string, {scrollLeft: number; scrollTop: number}>();
  const restoring = new Set<string>();
  for (const [id, p] of Object.entries(readWorkbookGridPositions(initialPositions))) {
    sheetScroll.set(id, {scrollLeft: p.scrollLeft, scrollTop: p.scrollTop}); restoring.add(id);
    if (p.split) paneStates.set(id, {key: +p.split.horizontal * 2 + +p.split.vertical, activePaneId: p.split.activePaneId, scrolls: p.split.scrolls});
  }
  let drag: {id: number; point: GridHitTestPoint; scrollbar: GridRootScrollbarAxisModel; start: typeof state; layout: Frame["frame"]["layout"]} | null = null;
  const listeners = new Set<() => void>();
  const publish = (next: GridViewportState, force = false) => {
    if (!force && next.width === state.width && next.height === state.height && next.scrollLeft === state.scrollLeft && next.scrollTop === state.scrollTop) return false;
    state = Object.freeze({...next});
    for (const listener of [...listeners]) {
      try {listener();} catch (error) {try {onListenerError(error);} catch { /* Reporting cannot reject scrolling. */ }}
    }
    return true;
  };
  const scrollTo = (left: number, top: number, force = false) => {
    const pane = activePane();
    const scrollLeft = Math.min(normalize(left), pane ? Math.max(0, frame!.frame.layout.width - pane.sheetViewport.width) : frame?.scrollbarModel.horizontal?.maxScroll ?? 0);
    const scrollTop = Math.min(normalize(top), pane ? Math.max(0, frame!.frame.layout.height - pane.sheetViewport.height) : frame?.scrollbarModel.vertical?.maxScroll ?? 0);
    const saved = frame && paneStates.get(frame.sheetId), split = frame?.frame.renderTransaction.splitPane;
    if (saved && split?.enabled) {
      const peers = getGridSplitPaneAxisPeers(split.panes, saved.activePaneId), scrolls = {...saved.scrolls};
      for (const id of peers.horizontal) scrolls[id] = {...scrolls[id]!, scrollLeft};
      for (const id of peers.vertical) scrolls[id] = {...scrolls[id]!, scrollTop};
      paneStates.set(frame!.sheetId, {...saved, scrolls});
    }
    return publish({...state, scrollLeft, scrollTop}, force);
  };
  return {
    snapshot: () => state,
    /** Only settled geometry is persisted; initial 1px hosts cannot erase seeds. */
    capturePositions: (): WorkbookGridPositions | undefined => {
      if (!frame || restoring.has(frame.sheetId) || state.width <= frame.frame.renderTransaction.sheetSurfaceRect.left || state.height <= frame.frame.renderTransaction.sheetSurfaceRect.top) return;
      const positions: Record<string, WorkbookGridSheetPosition> = Object.fromEntries(sheetScroll);
      positions[frame.sheetId] = {scrollLeft: state.scrollLeft, scrollTop: state.scrollTop};
      for (const [id, p] of paneStates) if (positions[id]) positions[id] = {...positions[id], split: {
        horizontal: !!(p.key & 2), vertical: !!(p.key & 1), activePaneId: p.activePaneId, scrolls: p.scrolls}};
      return ownData(positions);
    },
    /** Resolve pane state inside renderer; the host only supplies semantic snapshots/options. */
    createFrame: (snapshot: Parameters<typeof createWorkbookGridFrame>[0], options: Parameters<typeof createWorkbookGridFrame>[2] = {},
      tablePreview: Parameters<typeof createWorkbookGridFrame>[3] = null, fillPreview: Parameters<typeof createWorkbookGridFrame>[4] = null) => {
      const currentSheetOptions = options.splitPaneSheetId === undefined || options.splitPaneSheetId === snapshot.activeSheetId;
      const requested = currentSheetOptions ? options.splitPane : null;
      const preference = requested?.preference;
      const horizontal = Number.isFinite(preference?.horizontalRatio);
      const vertical = Number.isFinite(preference?.verticalRatio);
      const key = +horizontal * 2 + +vertical;
      let saved = paneStates.get(snapshot.activeSheetId);
      if (saved?.key !== key) saved = undefined;
      // Sheet coordinates scale with zoom; keep the leading cell and its fraction
      // in every pane, including panes that are not currently active.
      const ratio = frame?.sheetId === snapshot.activeSheetId ? snapshot.workbook.sheet(snapshot.activeSheetId).zoom / 100 / frame.zoom : 1;
      const scaleScroll = (position: {scrollLeft: number; scrollTop: number}) => ({scrollLeft: position.scrollLeft * ratio, scrollTop: position.scrollTop * ratio});
      if (saved && ratio !== 1) saved = {...saved, scrolls: Object.fromEntries(Object.entries(saved.scrolls).map(([id, position]) => [id, scaleScroll(position!)]))};
      const viewport = restoring.has(snapshot.activeSheetId) || frame && frame.sheetId !== snapshot.activeSheetId
        ? {...state, ...(sheetScroll.get(snapshot.activeSheetId) ?? {scrollLeft: 0, scrollTop: 0})} : {...state, ...scaleScroll(state)};
      let next = createWorkbookGridFrame(snapshot, viewport, {...options, splitPane: requested ? {...requested,
        ...(saved ? {activePaneId: saved.activePaneId, scrolls: saved.scrolls} : {})} : null}, tablePreview, fillPreview);
      const split = next.frame.renderTransaction.splitPane;
      if (split?.enabled && (!saved || split.panes.some(pane => !saved!.scrolls[pane.id]) || !split.panes.some(pane => pane.id === saved!.activePaneId))) {
        const surface = next.frame.renderTransaction.sheetSurfaceRect;
        const scrolls: GridSplitPaneScrollPositions = {...saved?.scrolls};
        for (const pane of split.panes) {
          const supplied = requested?.scrolls?.[pane.id];
          scrolls[pane.id] = scrolls[pane.id] ?? {
            scrollLeft: normalize(supplied?.scrollLeft ?? viewport.scrollLeft + (pane.rect.left > surface.left ? surface.width * (split.verticalRatio ?? 0) : 0)),
            scrollTop: normalize(supplied?.scrollTop ?? viewport.scrollTop + (pane.rect.top > surface.top ? surface.height * (split.horizontalRatio ?? 0) : 0)),
          };
        }
        saved = {key, activePaneId: split.activePaneId, scrolls};
        next = createWorkbookGridFrame(snapshot, viewport, {...options, splitPane: {...requested, ...saved}}, tablePreview, fillPreview);
      }
      // Host subscriptions can deliver the new session before its view options.
      // A frame carrying another sheet's options must not erase retained panes.
      if (currentSheetOptions) preparedPanes.set(next, horizontal || vertical ? saved ?? null : null);
      return next;
    },
    activatePane: (point: GridHitTestPoint) => {
      const split = frame?.frame.renderTransaction.splitPane;
      const saved = frame && paneStates.get(frame.sheetId);
      if (!split?.enabled || !saved || !Number.isFinite(point.x) || !Number.isFinite(point.y)) return false;
      const pane = getGridSplitPaneAtPoint(split, point);
      if (!pane || pane.id === saved.activePaneId) return false;
      const position = saved.scrolls[pane.id] ?? pane.scroll;
      paneStates.set(frame!.sheetId, {...saved, activePaneId: pane.id}); drag = null;
      return scrollTo(position.scrollLeft, position.scrollTop, true);
    },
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
      const ratio = frame?.sheetId === next.sheetId ? next.zoom / frame.zoom : 1;
      const anchored = {scrollLeft: state.scrollLeft * ratio, scrollTop: state.scrollTop * ratio};
      const liveSheets = new Set(next.sheetIds);
      for (const id of sheetScroll.keys()) if (!liveSheets.has(id)) sheetScroll.delete(id);
      for (const id of restoring) if (!liveSheets.has(id)) restoring.delete(id);
      for (const id of paneStates.keys()) if (!liveSheets.has(id)) paneStates.delete(id);
      const prepared = preparedPanes.get(next);
      if (prepared) paneStates.set(next.sheetId, prepared);
      else if (prepared === null) paneStates.delete(next.sheetId);
      const panePosition = next.frame.renderTransaction.splitPane?.enabled ? prepared?.scrolls[prepared.activePaneId] : undefined;
      const surface = next.frame.renderTransaction.sheetSurfaceRect;
      // Preserve later user navigation while initial/hidden geometry is unavailable.
      if (unmeasured?.sheetId !== next.sheetId) unmeasuredReveal = false;
      else unmeasuredReveal ||= unmeasured.selectionFocus.row !== next.selectionFocus.row
        || unmeasured.selectionFocus.col !== next.selectionFocus.col || !!next.editor && next.editor.id !== unmeasured.editor?.id;
      // Keep the last settled frame as the owner of offsets and reveal comparisons.
      if (state.width <= surface.left || state.height <= surface.top) {unmeasured = next; return false;}
      const revealAfterTransition = unmeasuredReveal;
      unmeasured = null; unmeasuredReveal = false;
      const seeded = restoring.delete(next.sheetId);
      if (seeded || frame && frame.sheetId !== next.sheetId) {
        if (frame && frame.sheetId !== next.sheetId && liveSheets.has(frame.sheetId)) sheetScroll.set(frame.sheetId, {scrollLeft: state.scrollLeft, scrollTop: state.scrollTop});
        const restored = sheetScroll.get(next.sheetId) ?? {scrollLeft: 0, scrollTop: 0};
        frame = next; drag = null; pendingReveal = revealAfterTransition;
        const changed = scrollTo(panePosition?.scrollLeft ?? restored.scrollLeft, panePosition?.scrollTop ?? restored.scrollTop);
        if (!pendingReveal) return changed;
      }
      if (drag && (drag.layout !== next.frame.layout || drag.start.width !== state.width || drag.start.height !== state.height)) drag = null;
      const editorStarted = next.editor && (revealAfterTransition || next.editor.id !== frame?.editor?.id);
      pendingReveal ||= revealAfterTransition || !!frame && (editorStarted || frame.selectionFocus.row !== next.selectionFocus.row || frame.selectionFocus.col !== next.selectionFocus.col);
      const reveal = pendingReveal && state.width > surface.left && state.height > surface.top;
      const targetRect = editorStarted ? next.editor!.anchorRect : next.selectionFocusRect;
      frame = next;
      if (reveal && targetRect && (editorStarted || next.selectionFocus.axis !== "none")) {
        pendingReveal = false;
        const transaction = next.frame.renderTransaction;
        const pane = activePane();
        const rect = pane?.viewportRect;
        const width = rect ? Math.max(0, Math.min(rect.left + rect.width, next.scrollbarModel.vertical?.track.left ?? state.width) - rect.left) : state.width - (next.scrollbarModel.vertical ? next.scrollbarModel.thickness : 0);
        const height = rect ? Math.max(0, Math.min(rect.top + rect.height, next.scrollbarModel.horizontal?.track.top ?? state.height) - rect.top) : state.height - (next.scrollbarModel.horizontal ? next.scrollbarModel.thickness : 0);
        const target = resolveGridRootScrollIntoView({chrome: {rowHeaderWidth: pane ? 0 : transaction.sheetSurfaceRect.left, columnHeaderHeight: pane ? 0 : transaction.sheetSurfaceRect.top}, freeze: transaction.freeze, currentScroll: state,
          model: {viewportWidth: width, viewportHeight: height}, targetRect});
        return scrollTo(!editorStarted && next.selectionFocus.axis === "row" ? state.scrollLeft : target.scrollLeft,
          !editorStarted && next.selectionFocus.axis === "column" ? state.scrollTop : target.scrollTop);
      }
      return scrollTo(panePosition?.scrollLeft ?? anchored.scrollLeft, panePosition?.scrollTop ?? anchored.scrollTop);
    },
    wheel: (wheel: GridRootWheelScrollIntent) => {
      if (!frame || !Number.isFinite(wheel.deltaX) || !Number.isFinite(wheel.deltaY)) return false;
      const pane = activePane();
      const model = {viewportWidth: pane?.sheetViewport.width ?? state.width, viewportHeight: pane?.sheetViewport.height ?? state.height,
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
