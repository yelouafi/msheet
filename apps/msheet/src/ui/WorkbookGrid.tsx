import {LazySurfaceBoundary} from "./kit/lazy-surface";
import {workspaceSurfaces} from "./workspace-surfaces";
import {announceReferencePickGesture} from "./controls/use-reference-pick-field";
import {PICK_ONLY_ATTRIBUTE, PICK_TARGET_ATTRIBUTE} from "./kit/ModalDialog";
const PICK_ONLY_SELECTOR = `[${PICK_ONLY_ATTRIBUTE}]`;
import {useSurfaceModalHost} from "./surface-modal-host";
import {getWorkbookNoteReadModel} from "./spreadsheet-ui-session";
import {hitTestWorkbookTableSelection, getWorkbookHeaderResizeTarget} from "@msheet/renderer";
import {createWorkbookBrowserRowHeightResolver, createWorkbookBrowserHeaderAutoFitResolver} from "./workbook-row-height-measurement";
import {WorkbookPivotReportFilterOverlay} from "./WorkbookPivotReportFilterOverlay";
import {WorkbookPivotMemberOverlay} from "./WorkbookPivotMemberOverlay";
import {WorkbookPivotFieldOverlay} from "./WorkbookPivotFieldOverlay";
import {getUiStrings} from "./ui-messages";
import type {WorkbookGridView} from "./spreadsheet-ui-renderer";
import {WorkbookHyperlinkDialog} from "./WorkbookHyperlinkDialog";
import {openSafeHyperlinkUrl} from "./hyperlink-browser";
import {WorkbookContextMenu} from "./WorkbookContextMenu";
import {POPUP_SURFACE_SELECTOR} from "./kit/Popover";
import {runWorkbookContextClipboard} from "./workbook-context-clipboard";
import {getWorkbookContextMenuTarget} from "./spreadsheet-ui-renderer";
import {WorkbookOutlineOverlay} from "./WorkbookOutlineOverlay";
import {WorkbookImageOverlay} from "./WorkbookImageOverlay";
import {WorkbookSlicerOverlay} from "./WorkbookSlicerOverlay";
import {WorkbookChartOverlay} from "./WorkbookChartOverlay";
import {WorkbookValidationControlOverlay} from "./WorkbookValidationControlOverlay";
import { useCallback, useEffect, useLayoutEffect, useMemo, useRef, useState, useSyncExternalStore } from "react";
import { createWorkbookAutofill, hitTestWorkbookAutofill, createWorkbookTableResize, hitTestWorkbookTableResize, createWorkbookGridFrame, createWorkbookGridViewport, createWorkbookHeaderResize, getWorkbookHeaderResizeCursor, hitTestWorkbookGridCell, hitTestWorkbookGridHeader } from "@msheet/renderer";
import type { WorkbookInteractionController, WorkbookInteractionResult } from "@msheet/interaction";
import type { WorkbookSession } from "./spreadsheet-ui-session";
import type { DisplayLanguageSetting } from "./display-language";
import { WorkbookGridCanvas } from "./WorkbookGridCanvas";
import { WorkbookCheckboxOverlay } from "./WorkbookCheckboxOverlay";
import { WorkbookTableTotalOverlay } from "./WorkbookTableTotalOverlay";
import { WorkbookTableFilterOverlay } from "./WorkbookTableFilterOverlay";
import { WorkbookCellEditor } from "./WorkbookCellEditor";
import { handleWorkbookTextPasteEvent } from "./workbook-text-paste-event";
import { handleWorkbookTextCopyEvent, handleWorkbookTextCutEvent } from "./workbook-text-copy-event";
import { useDocumentFontVersion } from "./use-document-font-version";
import type {WorkbookPositionBinding} from "../browser-persistence/workbook-position";

interface WorkbookGridProps {
  position?: WorkbookPositionBinding;
  view?: WorkbookGridView;
  editorFocus?: boolean;
  session: WorkbookSession;
  controller: WorkbookInteractionController;
  viewport: Parameters<typeof createWorkbookGridFrame>[1];
  options?: Parameters<typeof createWorkbookGridFrame>[2];
  displayLanguage?: DisplayLanguageSetting;
  onOutcome(outcome: WorkbookInteractionResult): void;
  onError(error: unknown): void;
  /** The context menu's "Data validation…": opens the workspace's data validation panel (absent outside a workspace). */
  onOpenDataValidation?(): void;
}

/** DOM host for replacement frames. Session/controller ownership stays with the caller. */
export function WorkbookGrid({view, session, controller, viewport, options, displayLanguage, onOutcome, onError, editorFocus = true, position, onOpenDataValidation}: WorkbookGridProps) {
  const {t} = getUiStrings(displayLanguage);
  useEffect(() => {const cancel = () => {view?.cancelSplitDrag();}; window.addEventListener("blur", cancel); return () => {window.removeEventListener("blur", cancel); cancel();};}, [view]);
  useLayoutEffect(() => session.attachRowHeightResolver(createWorkbookBrowserRowHeightResolver(document)), [session]);
  const autoFit = useMemo(() => createWorkbookBrowserHeaderAutoFitResolver(document), []);
  const snapshot = useSyncExternalStore(session.subscribe, session.snapshot);
  const fontVersion = useDocumentFontVersion();
  const errorHandler = useRef(onError); errorHandler.current = onError;
  useLayoutEffect(() => {
    const refresh = session.refreshRowHeights();
    let active = true;
    void refresh.result.then(outcome => {
      if (active && outcome.status === "rejected" && outcome.code !== "canceled" && outcome.code !== "disposed")
        errorHandler.current(new Error(outcome.message));
    }, error => {if (active) errorHandler.current(error);});
    return () => {active = false; refresh.cancel();};
  }, [session, fontVersion]);
  const scroll = useMemo(() => createWorkbookGridViewport(viewport, error => errorHandler.current(error), position?.initialPositions), [session, position]);
  const currentViewport = useSyncExternalStore(scroll.subscribe, scroll.snapshot);
  const resize = useMemo(() => createWorkbookHeaderResize(error => errorHandler.current(error)), [session]);
  const tableResize = useMemo(() => createWorkbookTableResize(error => errorHandler.current(error)), [session]);
  const autofill = useMemo(() => createWorkbookAutofill(error => errorHandler.current(error)), [session]);
  const fillPreview = useSyncExternalStore(autofill.subscribe, autofill.snapshot);
  const tablePreview = useSyncExternalStore(tableResize.subscribe, tableResize.snapshot);
  const resizePreview = useSyncExternalStore(resize.subscribe, resize.snapshot);
  useEffect(() => {const cancel = () => {resize.cancel(); session.cancelHeaderAutoFit();}; window.addEventListener("blur", cancel); return () => {window.removeEventListener("blur", cancel); session.cancelHeaderAutoFit();};}, [resize, session]);
  const [hoverPoint, setHoverPoint] = useState<{x: number; y: number} | null>(null);
  useLayoutEffect(() => {scroll.syncViewport(viewport);}, [scroll, viewport.width, viewport.height, viewport.scrollLeft, viewport.scrollTop]);
  const model = useMemo(() => scroll.createFrame(snapshot, options, tablePreview, fillPreview), [scroll, snapshot, currentViewport, options, fontVersion, tablePreview, fillPreview]);
  useLayoutEffect(() => {scroll.reconcile(model);}, [scroll, model]);
  useLayoutEffect(() => {
    if (!position) return;
    const detach = position.attachViewport(scroll.capturePositions);
    const stop = scroll.subscribe(position.viewportChanged);
    if (scroll.capturePositions()) position.viewportChanged();
    return () => {stop(); detach();};
  }, [scroll, position]);
  useLayoutEffect(() => {resize.reconcile(model);}, [resize, model]);
  useLayoutEffect(() => {tableResize.reconcile(model);}, [tableResize, model]);
  useEffect(() => {const cancel = () => tableResize.cancel(); window.addEventListener("blur", cancel); return () => {window.removeEventListener("blur", cancel); tableResize.cancel();};}, [tableResize]);
  useLayoutEffect(() => {autofill.reconcile(model);}, [autofill, model]);
  useEffect(() => {const cancel = () => autofill.cancel(); window.addEventListener("blur", cancel); return () => {window.removeEventListener("blur", cancel); autofill.cancel();};}, [autofill]);
  const root = useRef<HTMLDivElement>(null);
  const pointerEpoch = useRef(0);
  const dragPoint = useRef<{kind?: "table" | "fill"; id: number; point: {x: number; y: number}; time?: number} | null>(null);
  const animation = useRef<number | null>(null);
  const dragTick = useRef<(time: number) => void>(() => {});
  const scheduleDrag = () => {
    if (animation.current === null) animation.current = requestAnimationFrame(time => dragTick.current(time));
  };
  const stopDrag = () => {
    dragPoint.current = null;
    if (animation.current !== null) cancelAnimationFrame(animation.current);
    animation.current = null;
  };
  const moveSelectionPointer = (id: number, point: {x: number; y: number}) => {
    const selection = controller.getSelectionPointer(id, true);
    if (!selection) return;
    const header = hitTestWorkbookGridHeader(model, point);
    if (header && header.kind === selection.axis) observe(controller.moveHeaderPointer(id, selection.sheetId, header));
    else {
      const cell = hitTestWorkbookGridCell(model, point) ?? scroll.dragSelection(point, selection.axis, 0)?.cell;
      if (cell) observe(controller.moveCellPointer(id, selection.sheetId, cell));
    }
  };
  dragTick.current = time => {
    animation.current = null;
    const pointer = dragPoint.current;
    if (!pointer) return;
    if (pointer.kind === "fill") {
      autofill.reconcile(model);
      if (!autofill.snapshot()) {stopDrag(); return;}
      const scrolling = scroll.dragTableResize(pointer.point, pointer.time === undefined ? 16 : time - pointer.time);
      pointer.time = time;
      autofill.move(model, pointer.id, pointer.point, scroll.snapshot());
      if (scrolling) scheduleDrag();
      return;
    }
    if (pointer.kind === "table") {
      tableResize.reconcile(model);
      if (!tableResize.snapshot()) {stopDrag(); return;}
      const scrolling = scroll.dragTableResize(pointer.point, pointer.time === undefined ? 16 : time - pointer.time);
      pointer.time = time;
      tableResize.move(model, pointer.id, pointer.point, scroll.snapshot());
      if (scrolling) scheduleDrag();
      return;
    }
    const selection = controller.getSelectionPointer(pointer.id);
    if (!selection) {
      if (controller.getState().cellSelectionPointerId === pointer.id) scheduleDrag();
      else stopDrag();
      return;
    }
    const next = scroll.dragSelection(pointer.point, selection.axis, pointer.time === undefined ? 16 : time - pointer.time);
    pointer.time = time;
    if (next?.cell) observe(controller.moveCellPointer(pointer.id, selection.sheetId, next.cell));
    if (next?.scrolling) scheduleDrag();
  };
  useEffect(() => {
    const cancel = () => {pointerEpoch.current++; stopDrag(); controller.cancelPointers(); scroll.cancelPointer(); resize.cancel();};
    window.addEventListener("blur", cancel);
    return () => {window.removeEventListener("blur", cancel); cancel();};
  }, [controller, scroll, resize]);
  useEffect(() => {
    const host = root.current;
    if (!host) return;
    const wheel = (event: WheelEvent) => {
      if (event.defaultPrevented || event.ctrlKey || event.target instanceof Element && event.target.closest(`${POPUP_SURFACE_SELECTOR}, [role="listbox"]`)) return;
      event.preventDefault();
      const rect = host.getBoundingClientRect();
      scroll.activatePane({x: event.clientX - rect.left, y: event.clientY - rect.top});
      scroll.wheel({deltaX: event.deltaX, deltaY: event.deltaY, deltaMode: event.deltaMode === 1 ? "line" : event.deltaMode === 2 ? "page" : "pixel", shiftKey: event.shiftKey});
    };
    host.addEventListener("wheel", wheel, {passive: false});
    return () => {host.removeEventListener("wheel", wheel);};
  }, [scroll]);
  // Note, Paste special, Hyperlink and Remove duplicates use the surface modal slot (rendered by the workspace, or here
  // outside one, where a session switch clears them as the workspace's reset does).
  const modalHost = useSurfaceModalHost(), standaloneModal = modalHost.standalone ? modalHost.modal : undefined;
  useEffect(() => () => {
    if (modalHost.standalone) for (const id of ["note", "pasteSpecial", "hyperlink", "removeDuplicates"] as const) modalHost.close(id);
  }, [session]);
  const [contextMenu, setContextMenu] = useState<{id: number; prepared: Extract<Awaited<ReturnType<WorkbookSession["prepareContextMenu"]>>, {status: "ready"}>; anchor: {x: number; y: number}} | null>(null);
  const contextRequest = useRef(0);
  const closeContextMenu = useCallback((restoreFocus: boolean) => {contextRequest.current++; setContextMenu(null); if (restoreFocus) root.current?.focus({preventScroll: true});}, []);
  useEffect(() => () => {contextRequest.current++;}, [session]);
  useEffect(() => {if (contextMenu && contextMenu.prepared.snapshot !== snapshot) closeContextMenu(false);}, [snapshot, contextMenu, closeContextMenu]);
  // Size-only layout changes reflow menu placement without invalidating its target.
  // Dismiss on scroll during layout, before a new request can use that viewport.
  useLayoutEffect(() => {closeContextMenu(false);}, [currentViewport.scrollLeft, currentViewport.scrollTop, closeContextMenu]);
  const openContextMenu = async (point: {x: number; y: number} | null) => {
    const target = getWorkbookContextMenuTarget(model, point); if (!target) return;
    const request = ++contextRequest.current; setContextMenu(null); controller.cancelPointers();
    try {
      const prepared = await session.prepareContextMenu(target.sheetId, target.target);
      if (request !== contextRequest.current) return;
      if (prepared.status === "rejected") {onOutcome(prepared); return;}
      if (prepared.snapshot !== session.snapshot()) return;
      setContextMenu({id: request, prepared, anchor: target.anchor});
    } catch (error) {if (request === contextRequest.current) onError(error);}
  };
  const sheet = model.frame.renderTransaction.sheetSurfaceRect;
  const focusGrid = () => root.current?.focus({preventScroll: true});
  const observe = (operation: Promise<WorkbookInteractionResult>) => {void operation.then(onOutcome).catch(onError);};
  return <div ref={root} data-testid="workbook-grid" {...{[PICK_TARGET_ATTRIBUTE]: ""}} tabIndex={0} aria-label="Spreadsheet grid" aria-description={getWorkbookNoteReadModel(snapshot).note?t("note.indicator"):undefined}
    style={{position: "relative", width: currentViewport.width, height: currentViewport.height, outline: "none",
      cursor: tablePreview || hoverPoint && hitTestWorkbookTableResize(model, hoverPoint) ? "nwse-resize" : fillPreview || hoverPoint && hitTestWorkbookAutofill(model, hoverPoint) ? "crosshair" : resizePreview?.cursor ?? getWorkbookHeaderResizeCursor(model, hoverPoint) ?? hitTestWorkbookTableSelection(model, hoverPoint)?.cursor ?? model.selectionCursor}}
    onContextMenu={event => {
      if (event.target instanceof HTMLElement && event.target.closest("button,input,textarea,select,[role=menu]")) return;
      const rect = event.currentTarget.getBoundingClientRect(); event.preventDefault();
      const point = {x: event.clientX - rect.left, y: event.clientY - rect.top};
      scroll.activatePane(point);
      void openContextMenu(point);
    }}
    onFocus={event => {if (event.target === event.currentTarget && controller.getState().keyboardTarget !== "grid") observe(controller.dispatch({kind: "keyboardTarget", target: "grid"}));}}
    onPointerDown={event => {
      if (event.isPrimary === false || event.button !== 0 || event.target instanceof HTMLElement && event.target.closest("button,input,textarea,select")) return;
      if (autofill.snapshot()) return;
      const rect = event.currentTarget.getBoundingClientRect();
      const point = {x: event.clientX - rect.left, y: event.clientY - rect.top};
      // Shown through a modal range field's backdrop, the grid only takes selection gestures: no split, scrollbar,
      // resize or fill handles, and no hyperlinks.
      const pickOnly = event.currentTarget.closest(PICK_ONLY_SELECTOR) !== null;
      if (!pickOnly && view?.beginSplitDrag(model, event.pointerId, point)) {
        stopDrag(); controller.cancelPointers(); scroll.cancelPointer(); resize.cancel(); tableResize.cancel(); event.preventDefault();
        if (event.isTrusted) event.currentTarget.setPointerCapture?.(event.pointerId);
        return;
      }
      scroll.activatePane(point);
      if (!pickOnly && scroll.beginScrollbarPointer(event.pointerId, point)) {
        stopDrag(); controller.cancelPointers(); resize.cancel(); tableResize.cancel(); event.preventDefault();
        if (event.isTrusted) event.currentTarget.setPointerCapture?.(event.pointerId);
        return;
      }
      if (!pickOnly && tableResize.begin(model, event.pointerId, point)) {
        stopDrag(); dragPoint.current = {kind: "table", id: event.pointerId, point}; scheduleDrag();
        pointerEpoch.current++; controller.cancelPointers(); scroll.cancelPointer(); resize.cancel(); event.preventDefault(); focusGrid();
        if (event.isTrusted) event.currentTarget.setPointerCapture?.(event.pointerId);
        return;
      }
      tableResize.cancel();
      if (!pickOnly && autofill.begin(model, event.pointerId, point)) {
        stopDrag(); dragPoint.current = {kind: "fill", id: event.pointerId, point}; scheduleDrag();
        pointerEpoch.current++; controller.cancelPointers(); scroll.cancelPointer(); resize.cancel(); event.preventDefault(); focusGrid();
        if (event.isTrusted) event.currentTarget.setPointerCapture?.(event.pointerId);
        return;
      }
      if (!pickOnly && resize.begin(model, event.pointerId, point)) {
        stopDrag(); pointerEpoch.current++; controller.cancelPointers(); scroll.cancelPointer(); event.preventDefault(); focusGrid();
        if (event.isTrusted) event.currentTarget.setPointerCapture?.(event.pointerId);
        return;
      }
      resize.cancel();
      const tableSelection = hitTestWorkbookTableSelection(model, point);
      if (tableSelection) {
        stopDrag(); pointerEpoch.current++; controller.cancelPointers(); scroll.cancelPointer(); event.preventDefault();
        announceReferencePickGesture(event.currentTarget); focusGrid();
        observe(controller.dispatch({kind: "selectTable", ...tableSelection, detail: event.detail, add: event.ctrlKey || event.metaKey}));
        return;
      }
      const header = hitTestWorkbookGridHeader(model, point);
      const cell = header ? null : hitTestWorkbookGridCell(model, point);
      if (!header && !cell) {if (pickOnly) event.preventDefault(); return;}
      const hyperlink = cell && !pickOnly ? controller.handleHyperlinkPointer(snapshot.activeSheetId, cell, event.ctrlKey || event.metaKey, event.shiftKey) : null;
      if (hyperlink) {
        stopDrag(); pointerEpoch.current++; event.preventDefault();
        if (hyperlink.ok && hyperlink.kind === "external") openSafeHyperlinkUrl(hyperlink.url);
        focusGrid(); return;
      }
      event.preventDefault();
      // A cell or header selection begins: a focused reference field starts picking before the selection moves.
      announceReferencePickGesture(event.currentTarget);
      const epoch = ++pointerEpoch.current, priorFocus = document.activeElement;
      const operation = header ? controller.beginHeaderPointer(event.pointerId, snapshot.activeSheetId, header, event.shiftKey, event.ctrlKey || event.metaKey)
        : controller.beginCellPointer(event.pointerId, snapshot.activeSheetId, cell!, event.shiftKey, event.ctrlKey || event.metaKey);
      stopDrag(); dragPoint.current = {id: event.pointerId, point}; scheduleDrag();
      if (event.isTrusted) event.currentTarget.setPointerCapture?.(event.pointerId);
      void operation.then(outcome => {
        onOutcome(outcome);
        if (epoch !== pointerEpoch.current || !root.current
          || document.activeElement !== priorFocus && document.activeElement !== document.body && !root.current.contains(document.activeElement)) return;
        if (session.snapshot().editing) {
          if (editorFocus) root.current.querySelector<HTMLTextAreaElement>('textarea')?.focus({preventScroll: true});
        }
        else focusGrid();
      }).catch(onError);
    }}
    onPointerMove={event => {
      const pointerState = controller.getState();
      if (event.pointerType === "mouse" && (event.buttons & 1) === 0
        && (pointerState.cellSelectionPointerId === event.pointerId || pointerState.formulaReferencePointerId === event.pointerId)) {
        pointerEpoch.current++; stopDrag(); controller.cancelPointers(); return;
      }
      const rect = event.currentTarget.getBoundingClientRect();
      if (view?.moveSplitDrag(model, event.pointerId, {x: event.clientX - rect.left, y: event.clientY - rect.top})) {event.preventDefault(); return;}
      setHoverPoint({x: event.clientX - rect.left, y: event.clientY - rect.top});
      if (autofill.move(model, event.pointerId, {x: event.clientX - rect.left, y: event.clientY - rect.top}, scroll.snapshot())) {
        if (dragPoint.current?.id === event.pointerId) {dragPoint.current.point = {x: event.clientX - rect.left, y: event.clientY - rect.top}; scheduleDrag();}
        event.preventDefault(); return;
      }
      if (tableResize.move(model, event.pointerId, {x: event.clientX - rect.left, y: event.clientY - rect.top}, scroll.snapshot())) {
        if (dragPoint.current?.id === event.pointerId) {dragPoint.current.point = {x: event.clientX - rect.left, y: event.clientY - rect.top}; scheduleDrag();}
        event.preventDefault(); return;
      }
      if (resize.move(model, event.pointerId, {x: event.clientX - rect.left, y: event.clientY - rect.top})) {event.preventDefault(); return;}
      if (scroll.moveScrollbarPointer(event.pointerId, {x: event.clientX - rect.left, y: event.clientY - rect.top})) {event.preventDefault(); return;}
      const state = controller.getState();
      if (state.cellSelectionPointerId !== event.pointerId && state.formulaReferencePointerId !== event.pointerId) return;
      const point = {x: event.clientX - rect.left, y: event.clientY - rect.top};
      if (dragPoint.current?.id === event.pointerId) {dragPoint.current.point = point; scheduleDrag();}
      moveSelectionPointer(event.pointerId, point);
    }}
    onPointerLeave={() => setHoverPoint(null)}
    onPointerUp={event => {
      view?.endSplitDrag(event.pointerId);
      const rect = event.currentTarget.getBoundingClientRect();
      if (dragPoint.current?.id === event.pointerId && !dragPoint.current.kind) {
        moveSelectionPointer(event.pointerId, {x: event.clientX - rect.left, y: event.clientY - rect.top});
      }
      if (dragPoint.current?.id === event.pointerId) stopDrag();
      const fillCommand = autofill.end(model, event.pointerId, {x: event.clientX - rect.left, y: event.clientY - rect.top}, scroll.snapshot());
      if (fillCommand) observe(session.execute(fillCommand));
      const tableCommand = tableResize.end(model, event.pointerId, {x: event.clientX - rect.left, y: event.clientY - rect.top}, scroll.snapshot());
      if (tableCommand) observe(session.execute(tableCommand));
      const command = resize.end(model, event.pointerId);
      if (command) observe(session.execute(command));
      scroll.endScrollbarPointer(event.pointerId);
      observe(controller.finishCellPointer(event.pointerId));
      if (event.currentTarget.hasPointerCapture?.(event.pointerId)) event.currentTarget.releasePointerCapture(event.pointerId);
    }}
    onPointerCancel={event => {view?.cancelSplitDrag(event.pointerId);if (dragPoint.current?.id === event.pointerId) stopDrag(); autofill.cancelPointer(event.pointerId); resize.cancelPointer(event.pointerId); tableResize.cancelPointer(event.pointerId); scroll.endScrollbarPointer(event.pointerId); controller.endCellPointer(event.pointerId, true);}}
    onLostPointerCapture={event => {view?.cancelSplitDrag(event.pointerId);if (dragPoint.current?.id === event.pointerId) stopDrag(); autofill.cancelPointer(event.pointerId); resize.cancelPointer(event.pointerId); tableResize.cancelPointer(event.pointerId); scroll.endScrollbarPointer(event.pointerId); controller.endCellPointer(event.pointerId, true);}}
    onDoubleClick={event => {
      if (event.target !== event.currentTarget && !(event.target instanceof HTMLCanvasElement)) return;
      const rect = event.currentTarget.getBoundingClientRect();
      const point = {x: event.clientX - rect.left, y: event.clientY - rect.top};
      const header = getWorkbookHeaderResizeTarget(model, point);
      if (header) {
        const index = header.kind === "column" ? header.resizeCol : header.resizeRow;
        if (index !== null) {resize.cancel(); event.preventDefault(); observe(session.autoFitHeader(header.kind, index, autoFit));}
        return;
      }
      if (hitTestWorkbookTableSelection(model, point)) {event.preventDefault(); return;}
      if (!hitTestWorkbookGridCell(model, point)) return;
      if (!session.snapshot().editing) observe(controller.dispatch({kind: "beginEdit"}));
    }}
    onKeyDown={event => {
      if (event.target !== event.currentTarget || event.nativeEvent.isComposing || event.keyCode === 229) return;
      if (event.key === "Escape") session.cancelHeaderAutoFit();
      if (event.key === "ContextMenu" || event.key === "F10" && event.shiftKey) {event.preventDefault(); void openContextMenu(null); return;}
      if (event.key === "Escape" && view?.cancelSplitDrag()) {event.preventDefault(); return;}
      if (event.key === "Escape" && autofill.snapshot()) {autofill.cancel(); stopDrag(); event.preventDefault(); return;}
      if (event.key === "Escape" && tableResize.snapshot()) {tableResize.cancel(); event.preventDefault(); return;}
      if (event.key === "Escape" && resize.snapshot()) {resize.cancel(); event.preventDefault(); return;}
      const operation = controller.handleGridKey({key: event.key, shift: event.shiftKey, ctrl: event.ctrlKey, meta: event.metaKey, alt: event.altKey});
      if (operation) {event.preventDefault(); event.stopPropagation(); observe(operation);}
    }}
    onPaste={event => {
      if (event.target !== event.currentTarget) return;
      const operation = handleWorkbookTextPasteEvent(event, controller, "grid");
      if (operation) observe(operation);
    }}
    onCopy={event => {
      if (event.target !== event.currentTarget) return;
      try {
        const result = handleWorkbookTextCopyEvent(event, controller, "grid");
        if (result?.status === "rejected") onOutcome(result);
      } catch (error) {onError(error);}
    }}
    onCut={event => {
      if (event.target !== event.currentTarget) return;
      try {
        const result = handleWorkbookTextCutEvent(event, controller, "grid");
        if (result?.status === "rejected") onOutcome(result);
      } catch (error) {onError(error);}
    }}>
    <WorkbookGridCanvas model={model} paintCacheKey={fontVersion} />
    {view ? model.frame.renderTransaction.splitPane?.bars.map(bar => <div key={bar.axis} data-testid={bar.testId}
      role="separator" tabIndex={0} aria-orientation={bar.axis} aria-label={t(bar.axis === "horizontal" ? "view.splitHorizontally" : "view.splitVertically")}
      aria-valuemin={0} aria-valuemax={100} aria-valuenow={Math.round((model.frame.renderTransaction.splitPane![bar.axis === "horizontal" ? "horizontalRatio" : "verticalRatio"] ?? 0) * 100)}
      style={{position: "absolute", left: bar.rect.left, top: bar.rect.top, width: bar.rect.width, height: bar.rect.height, cursor: bar.cursor, zIndex: 30, background: "var(--color-border-strong)"}}
      onKeyDown={event => {
        const negative = bar.axis === "horizontal" ? "ArrowUp" : "ArrowLeft", positive = bar.axis === "horizontal" ? "ArrowDown" : "ArrowRight";
        if (event.key === negative || event.key === positive) {event.preventDefault(); event.stopPropagation(); view.stepSplitDivider(model, bar.axis, event.key === negative ? -1 : 1);}
        if (event.key === "Escape") {event.preventDefault(); event.stopPropagation(); view.cancelSplitDrag(); focusGrid();}
        if (event.key === "Delete" || event.key === "Backspace") {event.preventDefault(); event.stopPropagation(); view.setSplitRatio(model.sheetId, bar.axis, null); focusGrid();}
      }} />) : null}
    {standaloneModal?.id === "note" ? <LazySurfaceBoundary kind="modal" title={t(standaloneModal.args.mode === "view" ? "note.view" : getWorkbookNoteReadModel(snapshot).note ? "note.edit" : "note.add")}
      onClose={() => modalHost.close("note")} onReturnFocus={focusGrid}><workspaceSurfaces.WorkbookNoteDialog.Component session={session}
      mode={standaloneModal.args.mode} displayLanguage={displayLanguage} onClose={() => modalHost.close("note")} returnFocusToGrid={focusGrid} /></LazySurfaceBoundary> : null}
    {standaloneModal?.id === "hyperlink" ? <WorkbookHyperlinkDialog session={session} displayLanguage={displayLanguage}
      onClose={() => modalHost.close("hyperlink")} returnFocusToGrid={focusGrid} /> : null}
    {standaloneModal?.id === "removeDuplicates" ? <LazySurfaceBoundary kind="modal" title={t("toolbar.removeDuplicates.title")}
      onClose={() => modalHost.close("removeDuplicates")} onReturnFocus={focusGrid}><workspaceSurfaces.WorkbookRemoveDuplicatesDialog.Component session={session}
      displayLanguage={displayLanguage} onClose={() => modalHost.close("removeDuplicates")} returnFocusToGrid={focusGrid} /></LazySurfaceBoundary> : null}
    {standaloneModal?.id === "pasteSpecial" ? <LazySurfaceBoundary kind="modal" title={t("pasteSpecial.title")}
      onClose={() => modalHost.close("pasteSpecial")} onReturnFocus={focusGrid}><workspaceSurfaces.WorkbookPasteSpecialDialog.Component session={session}
      displayLanguage={displayLanguage} onOutcome={onOutcome} onError={onError} onClose={() => modalHost.close("pasteSpecial")} returnFocusToGrid={focusGrid} /></LazySurfaceBoundary> : null}
    {contextMenu && <WorkbookContextMenu key={contextMenu.id} frame={model} model={contextMenu.prepared.readModel} anchor={contextMenu.anchor} displayLanguage={displayLanguage}
      close={closeContextMenu} run={async item => {
        const isCurrent = () => session.snapshot() === contextMenu.prepared.snapshot;
        if (!isCurrent()) throw new Error("The context menu selection changed.");
        if (item.effect?.kind === "openNoteDialog") {modalHost.open({id: "note", args: {mode: item.effect.mode}}); return false;}
        if (item.effect?.kind === "openPasteSpecialDialog") {modalHost.open({id: "pasteSpecial"}); return false;}
        if (item.effect?.kind === "openHyperlinkDialog") {modalHost.open({id: "hyperlink"}); return false;}
        if (item.effect?.kind === "openRemoveDuplicatesDialog") {modalHost.open({id: "removeDuplicates"}); return false;}
        if (item.effect?.kind === "openDataValidationPanel") {onOpenDataValidation?.(); return false;}
        if (item.effect?.kind === "openHyperlink") {
          const destination = item.effect.destination;
          if (destination.kind === "external") openSafeHyperlinkUrl(destination.url);
          else session.select(destination.sheetId, destination.selection);
          focusGrid(); return;
        }
        const result = item.clipboard ? await runWorkbookContextClipboard(item.clipboard, controller, isCurrent, focusGrid)
          : item.command ? await session.execute(item.command) : null;
        if (result) {onOutcome(result); if (result.status === "rejected") throw new Error(result.message);}
        focusGrid();
      }} /> }
    <WorkbookOutlineOverlay model={model.outlines} displayLanguage={displayLanguage}
      dispatchCommand={command => session.execute(command).then(result => {onOutcome(result); return result;})}
      onError={onError} returnFocusToGrid={focusGrid} />
    {resizePreview && <>
      <div data-testid="workbook-resize-preview" style={{position: "absolute", ...resizePreview.line, background: "var(--color-accent)", pointerEvents: "none", zIndex: 4}} />
      <div data-testid="workbook-resize-size" style={{position: "absolute", left: resizePreview.badge.left, top: resizePreview.badge.top,
        width: resizePreview.badge.width, height: resizePreview.badge.height, display: "flex", alignItems: "center", justifyContent: "center",
        background: "var(--color-accent)", color: "var(--color-accent-fg)", borderRadius: 3, font: "12px monospace", overflow: "hidden", pointerEvents: "none", zIndex: 4}}>{resizePreview.badge.text}</div>
    </>}
    <div style={{position: "absolute", left: sheet.left, top: sheet.top, width: sheet.width, height: sheet.height, pointerEvents: "none", overflow: "hidden"}}>
      <div data-testid="workbook-sheet-object-layer" style={{position: "absolute", inset: 0, pointerEvents: "none", zIndex: 2}}>
      <WorkbookSlicerOverlay frame={model} applyAnchor={command => session.execute(command).then(onOutcome).catch(onError)} model={model.slicers} displayLanguage={displayLanguage} dispatchCommand={command => observe(session.execute(command))} selectObject={objectId => session.selectSheetObject(objectId)} returnFocusToGrid={focusGrid} />
      <WorkbookImageOverlay frame={model} model={model.images} applyAnchor={command => session.execute(command).then(onOutcome).catch(onError)} selectObject={objectId => session.selectSheetObject(objectId)} deleteObject={command => observe(session.execute(command))} returnFocusToGrid={focusGrid} />
      <WorkbookChartOverlay frame={model} applyAnchor={command => session.execute(command).then(onOutcome).catch(onError)} model={model.charts} displayLanguage={displayLanguage} selectObject={objectId => session.selectSheetObject(objectId)}
        openPivotReport={command => {observe(session.execute(command)); focusGrid();}} deleteObject={command => observe(session.execute(command))} returnFocusToGrid={focusGrid} />
      </div>
      {model.pivotOutline.map(outline => <div key={outline.id} style={{position: "absolute", ...outline.paneRect, overflow: "hidden", pointerEvents: "none", zIndex: 2}}>
        <div data-testid="pivot-table-outline-frame" style={{position: "absolute", ...outline.rect, boxSizing: "border-box", border: "1px solid #16a34a"}} />
      </div>)}
      <WorkbookPivotMemberOverlay models={model.pivotMembers} displayLanguage={displayLanguage} dispatchCommand={command => session.execute(command).then(result => {onOutcome(result); return result;})}
        onError={onError} returnFocusToGrid={focusGrid} />
      <WorkbookPivotFieldOverlay models={model.pivotFields} snapshot={snapshot} session={session} displayLanguage={displayLanguage} onError={onError} />
      <WorkbookPivotReportFilterOverlay models={model.pivotReportFilters} snapshot={snapshot} session={session} displayLanguage={displayLanguage} onError={onError} />
      <WorkbookCheckboxOverlay models={model.checkboxes} displayLanguage={displayLanguage} dispatchCommand={command => observe(session.execute(command))} />
      <WorkbookValidationControlOverlay model={model.validationControl} displayLanguage={displayLanguage} dispatchCommand={command => session.execute(command)} onError={onError} returnFocusToGrid={focusGrid} />
      <WorkbookTableTotalOverlay model={model.tableTotal} displayLanguage={displayLanguage} dispatchCommand={command => observe(session.execute(command))} />
      <WorkbookTableFilterOverlay models={model.tableFilters} snapshot={snapshot} displayLanguage={displayLanguage}
        dispatchCommand={command => session.execute(command).then(result => {onOutcome(result); return result;})} readSnapshot={session.snapshot} onError={onError} />
      <WorkbookCellEditor focus={editorFocus} model={model.editor} edit={snapshot.editing} controller={controller} displayLanguage={displayLanguage}
        onOutcome={onOutcome} onError={onError} returnFocusToGrid={focusGrid} />
    </div>
  </div>;
}
