import { memo, useCallback, useEffect, useLayoutEffect, useMemo, useRef, useState } from "react";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import { getAutofillPlan, type AutofillPlan } from "../engine/autofill";
import { CellRenderer } from "./CellRenderer";
import { BorderOverlay } from "./BorderOverlay";
import { CellEditor } from "./CellEditor";
import { ClipboardOverlay } from "./ClipboardOverlay";
import { FillHandleOverlay } from "./FillHandleOverlay";
import { RefHighlightOverlay } from "./RefHighlightOverlay";
import { ColumnHeaderCell } from "./ColumnHeader";
import { RowHeaderCell } from "./RowHeader";
import { getCellFromClientPoint, useActiveSheetLayoutMetrics } from "./layout/sheet-layout";
import { useCellMergeState } from "../store/selectors";
import { DEFAULT_COL_WIDTH, DEFAULT_ROW_HEIGHT, ROW_HEADER_WIDTH, COL_HEADER_HEIGHT } from "../engine/config";
import { SPREADSHEET_CLIPBOARD_MIME } from "../engine/clipboard";
import { cellKey } from "../engine/core/cell-address";
import type { CellData, MergeRegion, Worksheet } from "../engine/core/types";
import {
  getBoundsLayoutRect,
  getVisibleGridWindow,
  gridWindowToBounds,
  type GridLayoutMetrics,
  type GridWindow,
} from "../engine/layout";
import { expandBoundsToMergedRegions, getMergeInfo, normalizeBounds } from "../engine/merge-model";
import { formatCellValue } from "./cell-display";

const MIN_COL_WIDTH = 30;
const MIN_ROW_HEIGHT = 16;
const CELL_LINE_HEIGHT = 20;
const VIRTUAL_OVERSCAN_X = 240;
const VIRTUAL_OVERSCAN_Y = 96;

type ResizeAxis = "column" | "row";

interface ResizeSession {
  axis: ResizeAxis;
  index: number;
  startClientPos: number;
  startSize: number;
  currentSize: number;
}

interface ResizePreview {
  axis: ResizeAxis;
  currentClientPos: number;
  size: number;
}

interface MeasuredSize {
  width: number;
  height: number;
}

interface EditSnapshot {
  cell: { row: number; col: number };
  sheetId: string;
  value: string;
}

interface GridViewportState {
  scrollLeft: number;
  scrollTop: number;
  width: number;
  height: number;
}

function restoreEditorFocus(target: Element | null) {
  if (!(target instanceof HTMLInputElement || target instanceof HTMLTextAreaElement)) {
    return;
  }

  requestAnimationFrame(() => {
    if (!target.isConnected) return;
    target.focus();

    if (typeof target.setSelectionRange === "function") {
      const { editorSelectionStart, editorSelectionEnd } = useSpreadsheetStore.getState();
      target.setSelectionRange(editorSelectionStart, editorSelectionEnd);
    }
  });
}

export function Grid() {
  const rows = useSpreadsheetStore((s) => s.config.rows);
  const cols = useSpreadsheetStore((s) => s.config.cols);
  const gridRef = useRef<HTMLDivElement>(null);
  const dragCaptureTarget = useRef<HTMLDivElement | null>(null);
  const isDragging = useRef(false);
  const activePointerId = useRef<number | null>(null);
  const fillPreviewRef = useRef<AutofillPlan | null>(null);
  const resizeSessionRef = useRef<ResizeSession | null>(null);
  const lastEditSnapshotRef = useRef<EditSnapshot | null>(null);
  const autoExpandedRowBaseHeightsRef = useRef(new Map<string, number>());
  const layout = useActiveSheetLayoutMetrics();
  const [viewport, setViewport] = useState<GridViewportState>({
    scrollLeft: 0,
    scrollTop: 0,
    width: 0,
    height: 0,
  });
  const [fillPreview, setFillPreview] = useState<AutofillPlan | null>(null);
  const [isFillDragging, setIsFillDragging] = useState(false);
  const [resizePreview, setResizePreview] = useState<ResizePreview | null>(null);

  const rowKey = useCallback((sheetId: string, row: number) => `${sheetId}:${row}`, []);

  const clampResizeSize = useCallback((axis: ResizeAxis, size: number) => {
    const minSize = axis === "column" ? MIN_COL_WIDTH : MIN_ROW_HEIGHT;
    return Math.max(minSize, Math.round(size));
  }, []);

  const clearAutoExpandedRow = useCallback((sheetId: string, row: number) => {
    autoExpandedRowBaseHeightsRef.current.delete(rowKey(sheetId, row));
  }, [rowKey]);

  const measureViewport = useCallback(() => {
    const grid = gridRef.current;
    if (!grid) return;

    const rect = grid.getBoundingClientRect();
    const next: GridViewportState = {
      scrollLeft: grid.scrollLeft,
      scrollTop: grid.scrollTop,
      width: rect.width,
      height: rect.height,
    };

    setViewport((current) =>
      current.scrollLeft === next.scrollLeft &&
      current.scrollTop === next.scrollTop &&
      current.width === next.width &&
      current.height === next.height
        ? current
        : next,
    );
  }, []);

  useLayoutEffect(() => {
    measureViewport();

    const handleResize = () => {
      measureViewport();
    };

    window.addEventListener("resize", handleResize);
    return () => {
      window.removeEventListener("resize", handleResize);
    };
  }, [measureViewport]);

  const handleGridScroll = useCallback(() => {
    measureViewport();
  }, [measureViewport]);

  const effectiveViewport = useMemo(() => {
    const fallbackWidth = typeof window === "undefined" ? 0 : window.innerWidth;
    const fallbackHeight = typeof window === "undefined" ? 0 : window.innerHeight;

    return {
      left: viewport.scrollLeft,
      top: viewport.scrollTop,
      width: Math.max(0, (viewport.width || fallbackWidth) - ROW_HEADER_WIDTH),
      height: Math.max(0, (viewport.height || fallbackHeight) - COL_HEADER_HEIGHT),
    };
  }, [viewport]);

  const visibleWindow = useMemo(() => {
    return getVisibleGridWindow(layout, effectiveViewport, {
      x: VIRTUAL_OVERSCAN_X,
      y: VIRTUAL_OVERSCAN_Y,
    }) ?? {
      rowStart: 0,
      rowEnd: Math.max(0, rows - 1),
      colStart: 0,
      colEnd: Math.max(0, cols - 1),
    };
  }, [cols, effectiveViewport, layout, rows]);

  const getCellFromPoint = useCallback(
    (
      clientX: number,
      clientY: number,
      clampToGrid: boolean = false,
    ): { row: number; col: number } | null => {
      const grid = gridRef.current;
      if (!grid) return null;
      return getCellFromClientPoint(layout, grid, clientX, clientY, clampToGrid);
    },
    [layout],
  );

  const updateFillPreview = useCallback((nextPlan: AutofillPlan | null) => {
    fillPreviewRef.current = nextPlan;
    setFillPreview(nextPlan);
  }, []);

  const updateResizePreview = useCallback((clientPos: number) => {
    const session = resizeSessionRef.current;
    if (!session) return;

    const nextSize = clampResizeSize(session.axis, session.startSize + (clientPos - session.startClientPos));
    session.currentSize = nextSize;

    setResizePreview({
      axis: session.axis,
      size: nextSize,
      currentClientPos: session.startClientPos + (nextSize - session.startSize),
    });
  }, [clampResizeSize]);

  const finishResizeDrag = useCallback((commit: boolean) => {
    const session = resizeSessionRef.current;
    if (!session) return;

    if (commit) {
      const state = useSpreadsheetStore.getState();
      if (session.axis === "column") {
        state.setColumnWidth(session.index, session.currentSize);
      } else {
        clearAutoExpandedRow(state.activeSheetId, session.index);
        state.setRowHeight(session.index, session.currentSize);
      }
    }

    resizeSessionRef.current = null;
    setResizePreview(null);
  }, [clearAutoExpandedRow]);

  const startResizeDrag = useCallback(
    (axis: ResizeAxis, index: number, startClientPos: number, startSize: number) => {
      const initialSize = clampResizeSize(axis, startSize);
      resizeSessionRef.current = {
        axis,
        index,
        startClientPos,
        startSize: initialSize,
        currentSize: initialSize,
      };
      setResizePreview({
        axis,
        size: initialSize,
        currentClientPos: startClientPos,
      });
    },
    [clampResizeSize],
  );

  const handleColumnResizeStart = useCallback((col: number, startClientX: number, startWidth: number) => {
    startResizeDrag("column", col, startClientX, startWidth);
  }, [startResizeDrag]);

  const handleRowResizeStart = useCallback((row: number, startClientY: number, startHeight: number) => {
    startResizeDrag("row", row, startClientY, startHeight);
  }, [startResizeDrag]);

  const measureNaturalCellSize = useCallback((cell: CellData | undefined, text: string): MeasuredSize | null => {
    const measurement = document.createElement("div");
    measurement.dataset.autofitMeasure = "true";
    measurement.className = "relative flex h-full w-full items-center overflow-hidden px-1 text-[13px] select-none";
    const align = cell?.format?.align ?? (typeof cell?.value === "number" ? "right" : "left");
    measurement.style.justifyContent =
      align === "center" ? "center" : align === "right" ? "flex-end" : "flex-start";
    measurement.style.fontWeight = cell?.format?.bold ? "bold" : "normal";
    measurement.style.fontStyle = cell?.format?.italic ? "italic" : "normal";
    measurement.style.color = cell?.format?.textColor ?? "inherit";
    measurement.style.backgroundColor = cell?.format?.bgColor ?? "white";
    measurement.style.position = "fixed";
    measurement.style.left = "-99999px";
    measurement.style.top = "0";
    measurement.style.width = "max-content";
    measurement.style.minWidth = "0";
    measurement.style.maxWidth = "none";
    measurement.style.height = "auto";
    measurement.style.minHeight = "0";
    measurement.style.maxHeight = "none";
    measurement.style.overflow = "visible";
    measurement.style.visibility = "hidden";
    measurement.style.pointerEvents = "none";
    measurement.style.boxShadow = "none";
    measurement.style.display = "inline-flex";
    measurement.style.flex = "none";

    const inner = document.createElement("div");
    inner.className = "w-full break-words whitespace-pre-wrap leading-5";
    inner.style.textAlign = align;
    inner.textContent = text;
    measurement.appendChild(inner);

    document.body.appendChild(measurement);
    const rect = measurement.getBoundingClientRect();
    measurement.remove();

    return {
      width: Math.ceil(rect.width),
      height: Math.ceil(rect.height),
    };
  }, []);

  const getAutoFitSize = useCallback((axis: ResizeAxis, index: number) => {
    const state = useSpreadsheetStore.getState();
    const sheet = state.sheets[state.activeSheetId];
    if (!sheet) {
      return axis === "column" ? DEFAULT_COL_WIDTH : DEFAULT_ROW_HEIGHT;
    }

    const fallback = axis === "column" ? DEFAULT_COL_WIDTH : DEFAULT_ROW_HEIGHT;
    const limit = axis === "column" ? rows : cols;
    let maxSize = fallback;

    for (let offset = 0; offset < limit; offset++) {
      const row = axis === "column" ? offset : index;
      const col = axis === "column" ? index : offset;
      const merge = getMergeInfo(sheet, { row, col });

      if (merge && !merge.isAnchor) continue;
      if (merge) {
        const bounds = normalizeBounds(merge.region);
        const span = axis === "column"
          ? bounds.bottomRight.col - bounds.topLeft.col + 1
          : bounds.bottomRight.row - bounds.topLeft.row + 1;
        if (span > 1) continue;
      }

      const anchor = merge?.anchor ?? { row, col };
      const cell = sheet.cells[cellKey(anchor.row, anchor.col)];
      const text = formatCellValue(cell);
      if (text === "") continue;

      const naturalSize = measureNaturalCellSize(cell, text);
      if (!naturalSize) continue;

      maxSize = Math.max(maxSize, axis === "column" ? naturalSize.width : naturalSize.height);
    }

    return clampResizeSize(axis, maxSize);
  }, [clampResizeSize, cols, measureNaturalCellSize, rows]);

  const autoFitResize = useCallback((axis: ResizeAxis, index: number) => {
    finishResizeDrag(false);

    const nextSize = getAutoFitSize(axis, index);
    const state = useSpreadsheetStore.getState();
    if (axis === "column") {
      state.setColumnWidth(index, nextSize);
    } else {
      clearAutoExpandedRow(state.activeSheetId, index);
      state.setRowHeight(index, nextSize);
    }
  }, [clearAutoExpandedRow, finishResizeDrag, getAutoFitSize]);

  const autoAdjustRowHeightForCommittedEdit = useCallback((row: number, sheetId: string) => {
    const state = useSpreadsheetStore.getState();
    if (state.activeSheetId !== sheetId) return;

    const sheet = state.sheets[sheetId];
    if (!sheet) return;

    const key = rowKey(sheetId, row);
    const baseHeight =
      autoExpandedRowBaseHeightsRef.current.get(key)
      ?? sheet.rowHeights[row]
      ?? DEFAULT_ROW_HEIGHT;

    let nextHeight = baseHeight;

    for (let col = 0; col < cols; col++) {
      const merge = getMergeInfo(sheet, { row, col });
      if (merge && !merge.isAnchor) continue;
      if (merge) {
        const bounds = normalizeBounds(merge.region);
        if (bounds.bottomRight.row > bounds.topLeft.row) continue;
      }

      const anchor = merge?.anchor ?? { row, col };
      const cell = sheet.cells[cellKey(anchor.row, anchor.col)];
      const text = formatCellValue(cell);
      if (text === "") continue;

      const lineCount = Math.max(1, text.split(/\r?\n/).length);
      nextHeight = Math.max(nextHeight, baseHeight + ((lineCount - 1) * CELL_LINE_HEIGHT));
    }

    if (nextHeight > baseHeight) {
      autoExpandedRowBaseHeightsRef.current.set(key, baseHeight);
      if ((sheet.rowHeights[row] ?? DEFAULT_ROW_HEIGHT) !== nextHeight) {
        state.setRowHeight(row, nextHeight);
      }
      return;
    }

    clearAutoExpandedRow(sheetId, row);
    if ((sheet.rowHeights[row] ?? DEFAULT_ROW_HEIGHT) !== baseHeight) {
      state.setRowHeight(row, baseHeight);
    }
  }, [clearAutoExpandedRow, cols, rowKey]);

  const handleColumnResizeAutoFit = useCallback((col: number) => {
    autoFitResize("column", col);
  }, [autoFitResize]);

  const handleRowResizeAutoFit = useCallback((row: number) => {
    autoFitResize("row", row);
  }, [autoFitResize]);

  const updatePointerDrag = useCallback((clientX: number, clientY: number, clampToGrid: boolean) => {
    if (!isDragging.current) return;

    const coord = getCellFromPoint(clientX, clientY, clampToGrid);
    if (!coord) return;

    useSpreadsheetStore.getState().pointerMoveToCell(coord);
  }, [getCellFromPoint]);

  const stopPointerDrag = useCallback((clientX?: number, clientY?: number) => {
    if (!isDragging.current) return;

    if (clientX !== undefined && clientY !== undefined) {
      updatePointerDrag(clientX, clientY, true);
    }

    useSpreadsheetStore.getState().pointerUp();
    isDragging.current = false;
  }, [updatePointerDrag]);

  const handlePointerDown = useCallback(
    (e: React.PointerEvent<HTMLDivElement>) => {
      if (!e.isPrimary) return;
      if (e.pointerType === "mouse" && e.button !== 0) return;

      const coord = getCellFromPoint(e.clientX, e.clientY);
      if (!coord) return;

      e.preventDefault();
      activePointerId.current = e.pointerId;
      dragCaptureTarget.current = e.currentTarget;
      if (typeof e.currentTarget.setPointerCapture === "function") {
        e.currentTarget.setPointerCapture(e.pointerId);
      }

      const state = useSpreadsheetStore.getState();
      const activeEditor = state.isFormulaMode() ? document.activeElement : null;
      state.pointerDownOnCell(coord, e.shiftKey);

      const nextState = useSpreadsheetStore.getState();
      if (nextState.pointerMode === "formulaRef") {
        e.stopPropagation();
        restoreEditorFocus(activeEditor);
      } else {
        gridRef.current?.focus();
      }

      isDragging.current = true;
    },
    [getCellFromPoint],
  );

  const releasePointerCapture = useCallback((target: HTMLDivElement, pointerId: number) => {
    if (
      typeof target.hasPointerCapture === "function" &&
      target.hasPointerCapture(pointerId) &&
      typeof target.releasePointerCapture === "function"
    ) {
      target.releasePointerCapture(pointerId);
    }
  }, []);

  const handleFillHandleMouseDown = useCallback((e: React.MouseEvent<HTMLDivElement>) => {
    if (e.button !== 0) return;

    e.preventDefault();
    e.stopPropagation();

    const state = useSpreadsheetStore.getState();
    if (state.editingCell || state.isFormulaMode()) return;

    gridRef.current?.focus();
    updateFillPreview(null);
    setIsFillDragging(true);
  }, [updateFillPreview]);

  useEffect(() => {
    const handleWindowPointerMove = (event: PointerEvent) => {
      if (activePointerId.current !== event.pointerId) return;
      updatePointerDrag(event.clientX, event.clientY, true);
    };

    const clearPointerDrag = (event?: PointerEvent) => {
      if (event && activePointerId.current !== event.pointerId) return;

      if (event) {
        stopPointerDrag(event.clientX, event.clientY);
      } else {
        stopPointerDrag();
      }

      const captureTarget = dragCaptureTarget.current;
      if (captureTarget && activePointerId.current !== null) {
        releasePointerCapture(captureTarget, activePointerId.current);
      }

      activePointerId.current = null;
      dragCaptureTarget.current = null;
    };

    const handleWindowPointerUp = (event: PointerEvent) => {
      clearPointerDrag(event);
    };

    const handleWindowPointerCancel = (event: PointerEvent) => {
      clearPointerDrag(event);
    };

    const handleWindowBlur = () => {
      clearPointerDrag();
    };

    document.addEventListener("pointermove", handleWindowPointerMove);
    document.addEventListener("pointerup", handleWindowPointerUp);
    document.addEventListener("pointercancel", handleWindowPointerCancel);
    window.addEventListener("blur", handleWindowBlur);

    return () => {
      document.removeEventListener("pointermove", handleWindowPointerMove);
      document.removeEventListener("pointerup", handleWindowPointerUp);
      document.removeEventListener("pointercancel", handleWindowPointerCancel);
      window.removeEventListener("blur", handleWindowBlur);
    };
  }, [releasePointerCapture, stopPointerDrag, updatePointerDrag]);

  useEffect(() => {
    if (!isFillDragging) return;

    const handleWindowMouseMove = (event: MouseEvent) => {
      const coord = getCellFromPoint(event.clientX, event.clientY, true);
      if (!coord) return;
      const plan = getAutofillPlan(useSpreadsheetStore.getState().selection, coord);
      updateFillPreview(plan);
    };

    const stopFillDrag = (commit: boolean, event?: MouseEvent) => {
      if (commit && event) {
        const coord = getCellFromPoint(event.clientX, event.clientY, true);
        const plan = coord
          ? getAutofillPlan(useSpreadsheetStore.getState().selection, coord)
          : fillPreviewRef.current;

        if (coord && plan) {
          useSpreadsheetStore.getState().autofillSelectionTo(coord);
        }
      }

      updateFillPreview(null);
      setIsFillDragging(false);
    };

    const handleWindowMouseUp = (event: MouseEvent) => {
      stopFillDrag(true, event);
    };

    const handleWindowKeyDown = (event: KeyboardEvent) => {
      if (event.key === "Escape") {
        stopFillDrag(false);
      }
    };

    document.addEventListener("mousemove", handleWindowMouseMove);
    document.addEventListener("mouseup", handleWindowMouseUp);
    document.addEventListener("keydown", handleWindowKeyDown);

    return () => {
      document.removeEventListener("mousemove", handleWindowMouseMove);
      document.removeEventListener("mouseup", handleWindowMouseUp);
      document.removeEventListener("keydown", handleWindowKeyDown);
    };
  }, [getCellFromPoint, isFillDragging, updateFillPreview]);

  useEffect(() => {
    if (!resizePreview) return;

    const getClientPos = (event: MouseEvent) => (resizePreview.axis === "column" ? event.clientX : event.clientY);

    const handleWindowMouseMove = (event: MouseEvent) => {
      event.preventDefault();
      updateResizePreview(getClientPos(event));
    };

    const handleWindowMouseUp = () => {
      finishResizeDrag(true);
    };

    const handleWindowKeyDown = (event: KeyboardEvent) => {
      if (event.key === "Escape") {
        event.preventDefault();
        finishResizeDrag(false);
      }
    };

    const handleWindowBlur = () => {
      finishResizeDrag(false);
    };

    document.addEventListener("mousemove", handleWindowMouseMove);
    document.addEventListener("mouseup", handleWindowMouseUp);
    document.addEventListener("keydown", handleWindowKeyDown);
    window.addEventListener("blur", handleWindowBlur);

    return () => {
      document.removeEventListener("mousemove", handleWindowMouseMove);
      document.removeEventListener("mouseup", handleWindowMouseUp);
      document.removeEventListener("keydown", handleWindowKeyDown);
      window.removeEventListener("blur", handleWindowBlur);
    };
  }, [finishResizeDrag, resizePreview, updateResizePreview]);

  useEffect(() => {
    if (!resizePreview) return;

    const root = document.documentElement;
    const body = document.body;
    const cursor = resizePreview.axis === "column" ? "col-resize" : "row-resize";
    const previousRootCursor = root.style.cursor;
    const previousBodyCursor = body.style.cursor;
    const previousBodyUserSelect = body.style.userSelect;

    root.style.cursor = cursor;
    body.style.cursor = cursor;
    body.style.userSelect = "none";

    return () => {
      root.style.cursor = previousRootCursor;
      body.style.cursor = previousBodyCursor;
      body.style.userSelect = previousBodyUserSelect;
    };
  }, [resizePreview]);

  const handleDoubleClick = useCallback(
    (e: React.MouseEvent) => {
      const coord = getCellFromPoint(e.clientX, e.clientY);
      if (!coord) return;
      useSpreadsheetStore.getState().doubleClickCell(coord);
    },
    [getCellFromPoint],
  );

  const handleKeyDown = useCallback(
    (e: React.KeyboardEvent) => {
      const state = useSpreadsheetStore.getState();
      if (state.handleGridKey({
        key: e.key,
        shift: e.shiftKey,
        meta: e.metaKey,
        ctrl: e.ctrlKey,
        alt: e.altKey,
      })) {
        e.preventDefault();
      }
    },
    [],
  );

  const handleCopy = useCallback((e: React.ClipboardEvent<HTMLDivElement>) => {
    const state = useSpreadsheetStore.getState();
    if (state.editingCell) return;

    state.copy();

    const nextState = useSpreadsheetStore.getState();
    e.clipboardData.setData("text/plain", nextState.copySelectionAsTSV());

    const payload = nextState.getClipboardPayload();
    if (payload) {
      e.clipboardData.setData(
        SPREADSHEET_CLIPBOARD_MIME,
        JSON.stringify(payload),
      );
    }

    e.preventDefault();
  }, []);

  const handleCut = useCallback((e: React.ClipboardEvent<HTMLDivElement>) => {
    const state = useSpreadsheetStore.getState();
    if (state.editingCell) return;

    state.cut();

    const nextState = useSpreadsheetStore.getState();
    e.clipboardData.setData("text/plain", nextState.copySelectionAsTSV());

    const payload = nextState.getClipboardPayload();
    if (payload) {
      e.clipboardData.setData(
        SPREADSHEET_CLIPBOARD_MIME,
        JSON.stringify(payload),
      );
    }

    e.preventDefault();
  }, []);

  const handlePaste = useCallback((e: React.ClipboardEvent<HTMLDivElement>) => {
    const state = useSpreadsheetStore.getState();
    if (state.editingCell) return;

    const richPayload = e.clipboardData.getData(SPREADSHEET_CLIPBOARD_MIME);
    if (richPayload) {
      try {
        state.pasteClipboardPayload(JSON.parse(richPayload));
        e.preventDefault();
        return;
      } catch {
        // Fall back to plain text below.
      }
    }

    const text = e.clipboardData.getData("text/plain");
    if (text !== "") {
      state.pasteText(text);
      e.preventDefault();
      return;
    }

    state.paste();
    e.preventDefault();
  }, []);

  // Refocus grid when editing ends
  const editingCell = useSpreadsheetStore((s) => s.editingCell);
  const editingSheetId = useSpreadsheetStore((s) => s.editingSheetId);
  const editValue = useSpreadsheetStore((s) => s.editValue);
  useEffect(() => {
    if (editingCell && editingSheetId) {
      lastEditSnapshotRef.current = {
        cell: { row: editingCell.row, col: editingCell.col },
        sheetId: editingSheetId,
        value: editValue,
      };
      return;
    }

    const lastEdit = lastEditSnapshotRef.current;
    gridRef.current?.focus();
    if (!lastEdit) return;

    lastEditSnapshotRef.current = null;
    const state = useSpreadsheetStore.getState();
    const committedInput = state.getCellData(lastEdit.sheetId, lastEdit.cell.row, lastEdit.cell.col)?.input;
    if (committedInput !== lastEdit.value) return;

    requestAnimationFrame(() => {
      autoAdjustRowHeightForCommittedEdit(lastEdit.cell.row, lastEdit.sheetId);
    });
  }, [autoAdjustRowHeightForCommittedEdit, editValue, editingCell, editingSheetId]);

  const gridRect = resizePreview ? gridRef.current?.getBoundingClientRect() ?? null : null;
  const resizeCursor = resizePreview?.axis === "column" ? "col-resize" : "row-resize";
  const resizeGuideStyle = resizePreview && gridRect
    ? resizePreview.axis === "column"
      ? {
          left: `${resizePreview.currentClientPos}px`,
          top: `${gridRect.top}px`,
          height: `${gridRect.height}px`,
          width: "2px",
          transform: "translateX(-1px)",
        }
      : {
          top: `${resizePreview.currentClientPos}px`,
          left: `${gridRect.left}px`,
          width: `${gridRect.width}px`,
          height: "2px",
          transform: "translateY(-1px)",
        }
    : null;
  const resizeBadgeStyle = resizePreview && gridRect
    ? resizePreview.axis === "column"
      ? {
          left: `${resizePreview.currentClientPos + 8}px`,
          top: `${gridRect.top + 8}px`,
        }
      : {
          left: `${gridRect.left + 8}px`,
          top: `${resizePreview.currentClientPos + 8}px`,
        }
    : null;

  return (
    <div
      ref={gridRef}
      className="flex-1 overflow-auto outline-none relative select-none"
      tabIndex={0}
      onKeyDown={handleKeyDown}
      onCopy={handleCopy}
      onCut={handleCut}
      onPaste={handlePaste}
      onScroll={handleGridScroll}
    >
      {/* Corner cell */}
      <div
        className="absolute top-0 left-0 z-30 bg-gray-100 border-r border-b border-gray-300"
        style={{ width: `${ROW_HEADER_WIDTH}px`, height: `${COL_HEADER_HEIGHT}px` }}
      />

      {/* Sticky column headers */}
      <div
        className="sticky top-0 z-20"
        style={{
          marginLeft: `${ROW_HEADER_WIDTH}px`,
          width: `${layout.width}px`,
          height: `${COL_HEADER_HEIGHT}px`,
        }}
      >
        <ColumnHeaderRow
          layout={layout}
          window={visibleWindow}
          onResizeStart={handleColumnResizeStart}
          onResizeAutoFit={handleColumnResizeAutoFit}
        />
      </div>

      {/* Body: row headers + cells */}
      <div className="flex">
        <div
          className="sticky left-0 z-10 shrink-0"
          style={{
            width: `${ROW_HEADER_WIDTH}px`,
            height: `${layout.height}px`,
          }}
        >
          <RowHeaderColumn
            layout={layout}
            window={visibleWindow}
            onResizeStart={handleRowResizeStart}
            onResizeAutoFit={handleRowResizeAutoFit}
          />
        </div>
        <div
          data-testid="grid-surface"
          className="relative select-none"
          onPointerDown={handlePointerDown}
          onDoubleClick={handleDoubleClick}
          style={{
            touchAction: "none",
            width: `${layout.width}px`,
            height: `${layout.height}px`,
          }}
        >
          <CellGrid layout={layout} window={visibleWindow} />
          <BorderOverlay layout={layout} />
          <FillHandleOverlay
            layout={layout}
            preview={fillPreview}
            onHandleMouseDown={handleFillHandleMouseDown}
          />
          <ClipboardOverlay layout={layout} />
          <RefHighlightOverlay layout={layout} />
          <CellEditor layout={layout} />
        </div>
      </div>
      {resizePreview && gridRect ? (
        <>
          <div
            data-testid="resize-overlay"
            aria-hidden="true"
            className="pointer-events-none fixed inset-0 z-40"
            style={{ cursor: resizeCursor }}
          />
          <div
            data-testid="resize-ghost-line"
            aria-hidden="true"
            className="pointer-events-none fixed z-50 bg-blue-500 shadow-[0_0_0_1px_rgba(59,130,246,0.3)]"
            style={resizeGuideStyle ?? undefined}
          />
          <div
            data-testid="resize-size-badge"
            aria-hidden="true"
            className="pointer-events-none fixed z-50 rounded bg-blue-600 px-2 py-1 text-[11px] font-medium text-white shadow-sm"
            style={resizeBadgeStyle ?? undefined}
          >
            {resizePreview.size}px
          </div>
        </>
      ) : null}
    </div>
  );
}

const ColumnHeaderRow = memo(function ColumnHeaderRow({
  layout,
  window,
  onResizeStart,
  onResizeAutoFit,
}: {
  layout: GridLayoutMetrics;
  window: GridWindow;
  onResizeStart: (col: number, startClientX: number, startWidth: number) => void;
  onResizeAutoFit: (col: number) => void;
}) {
  const columns = useMemo(
    () => Array.from(
      { length: Math.max(0, window.colEnd - window.colStart + 1) },
      (_, index) => window.colStart + index,
    ),
    [window],
  );

  return (
    <div className="relative h-full" style={{ width: `${layout.width}px` }}>
      {columns.map((col) => {
        const left = layout.columnBoundaries[col] ?? 0;
        const right = layout.columnBoundaries[col + 1] ?? left;

        return (
          <div
            key={col}
            className="absolute top-0"
            style={{ left: `${left}px` }}
          >
            <ColumnHeaderCell
              col={col}
              width={right - left}
              onResizeStart={onResizeStart}
              onResizeAutoFit={onResizeAutoFit}
            />
          </div>
        );
      })}
    </div>
  );
});

const RowHeaderColumn = memo(function RowHeaderColumn({
  layout,
  window,
  onResizeStart,
  onResizeAutoFit,
}: {
  layout: GridLayoutMetrics;
  window: GridWindow;
  onResizeStart: (row: number, startClientY: number, startHeight: number) => void;
  onResizeAutoFit: (row: number) => void;
}) {
  const rows = useMemo(
    () => Array.from(
      { length: Math.max(0, window.rowEnd - window.rowStart + 1) },
      (_, index) => window.rowStart + index,
    ),
    [window],
  );

  return (
    <div className="relative" style={{ width: `${ROW_HEADER_WIDTH}px`, height: `${layout.height}px` }}>
      {rows.map((row) => {
        const top = layout.rowBoundaries[row] ?? 0;
        const bottom = layout.rowBoundaries[row + 1] ?? top;

        return (
          <div
            key={row}
            className="absolute left-0"
            style={{ top: `${top}px` }}
          >
            <RowHeaderCell
              row={row}
              height={bottom - top}
              onResizeStart={onResizeStart}
              onResizeAutoFit={onResizeAutoFit}
            />
          </div>
        );
      })}
    </div>
  );
});

const CellGrid = memo(function CellGrid({
  layout,
  window,
}: {
  layout: GridLayoutMetrics;
  window: GridWindow;
}) {
  const mergesKey = useSpreadsheetStore((s) =>
    JSON.stringify(s.sheets[s.activeSheetId]?.merges ?? {}),
  );

  const cells = useMemo(() => {
    const visibleBounds = gridWindowToBounds(window);
    const renderBounds = expandBoundsToMergedRegions(
      { merges: JSON.parse(mergesKey) as Record<string, MergeRegion> } as Worksheet,
      visibleBounds,
    );
    const next: Array<{ row: number; col: number }> = [];

    for (let row = renderBounds.topLeft.row; row <= renderBounds.bottomRight.row; row++) {
      for (let col = renderBounds.topLeft.col; col <= renderBounds.bottomRight.col; col++) {
        next.push({ row, col });
      }
    }

    return next;
  }, [mergesKey, window]);

  return (
    <div className="absolute inset-0">
      {cells.map(({ row, col }) => (
        <CellSlot
          key={`${row},${col}`}
          layout={layout}
          row={row}
          col={col}
        />
      ))}
    </div>
  );
});

const CellSlot = memo(function CellSlot({
  layout,
  row,
  col,
}: {
  layout: GridLayoutMetrics;
  row: number;
  col: number;
}) {
  const merge = useCellMergeState(row, col);
  if (merge.isCovered) return null;

  const rect = getBoundsLayoutRect(layout, {
    topLeft: { row, col },
    bottomRight: {
      row: row + merge.rowSpan - 1,
      col: col + merge.colSpan - 1,
    },
  });

  if (!rect) return null;

  return (
    <div
      data-row={row}
      data-col={col}
      className="absolute min-h-0 min-w-0"
      style={{
        left: `${rect.left}px`,
        top: `${rect.top}px`,
        width: `${rect.width}px`,
        height: `${rect.height}px`,
        zIndex: 1,
      }}
    >
      <CellRenderer row={row} col={col} />
    </div>
  );
});
