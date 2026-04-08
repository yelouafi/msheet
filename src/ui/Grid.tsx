import { memo, useCallback, useEffect, useRef, useState } from "react";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import { getAutofillPlan, type AutofillPlan } from "../engine/autofill";
import { CellRenderer } from "./CellRenderer";
import { CellEditor } from "./CellEditor";
import { ClipboardOverlay } from "./ClipboardOverlay";
import { FillHandleOverlay } from "./FillHandleOverlay";
import { RefHighlightOverlay } from "./RefHighlightOverlay";
import { ColumnHeaders } from "./ColumnHeader";
import { RowHeaderCell } from "./RowHeader";
import { useCellMergeState } from "../store/selectors";
import { DEFAULT_COL_WIDTH, DEFAULT_ROW_HEIGHT, ROW_HEADER_WIDTH, COL_HEADER_HEIGHT } from "../engine/config";
import { SPREADSHEET_CLIPBOARD_MIME } from "../engine/clipboard";
import { cellKey } from "../engine/core/cell-address";
import { getMergeInfo, normalizeBounds } from "../engine/merge-model";
import { formatCellValue } from "./cell-display";

const MIN_COL_WIDTH = 30;
const MIN_ROW_HEIGHT = 16;
const CELL_LINE_HEIGHT = 20;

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
  const [fillPreview, setFillPreview] = useState<AutofillPlan | null>(null);
  const [isFillDragging, setIsFillDragging] = useState(false);
  const [resizePreview, setResizePreview] = useState<ResizePreview | null>(null);

  const rowKey = useCallback((sheetId: string, row: number) => `${sheetId}:${row}`, []);

  const clampResizeSize = useCallback((axis: ResizeAxis, size: number) => {
    const minSize = axis === "column" ? MIN_COL_WIDTH : MIN_ROW_HEIGHT;
    return Math.max(minSize, Math.round(size));
  }, []);

  // Use getState() for event handlers to avoid subscribing to sheets
  const getColWidth = useCallback(
    (col: number) => {
      const s = useSpreadsheetStore.getState();
      return s.sheets[s.activeSheetId]?.columnWidths[col] ?? DEFAULT_COL_WIDTH;
    },
    [],
  );
  const getRowHeight = useCallback(
    (row: number) => {
      const s = useSpreadsheetStore.getState();
      return s.sheets[s.activeSheetId]?.rowHeights[row] ?? DEFAULT_ROW_HEIGHT;
    },
    [],
  );

  const clearAutoExpandedRow = useCallback((sheetId: string, row: number) => {
    autoExpandedRowBaseHeightsRef.current.delete(rowKey(sheetId, row));
  }, [rowKey]);

  const getCellFromPoint = useCallback(
    (
      clientX: number,
      clientY: number,
      clampToGrid: boolean = false,
    ): { row: number; col: number } | null => {
      const grid = gridRef.current;
      if (!grid) return null;
      const rect = grid.getBoundingClientRect();
      let x = clientX - rect.left - ROW_HEADER_WIDTH + grid.scrollLeft;
      let y = clientY - rect.top - COL_HEADER_HEIGHT + grid.scrollTop;

      if (clampToGrid) {
        x = Math.max(0, x);
        y = Math.max(0, y);
      } else if (x < 0 || y < 0) {
        return null;
      }

      let col = 0;
      let accX = 0;
      while (col < cols && accX + getColWidth(col) <= x) {
        accX += getColWidth(col);
        col++;
      }
      if (col >= cols) col = cols - 1;

      let row = 0;
      let accY = 0;
      while (row < rows && accY + getRowHeight(row) <= y) {
        accY += getRowHeight(row);
        row++;
      }
      if (row >= rows) row = rows - 1;

      return { row, col };
    },
    [rows, cols, getColWidth, getRowHeight],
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

  const measureNaturalCellSize = useCallback((content: HTMLElement, text: string): MeasuredSize | null => {
    const measurement = content.cloneNode(true);
    if (!(measurement instanceof HTMLElement)) return null;

    measurement.dataset.autofitMeasure = "true";
    const measurementTextTarget =
      measurement.firstElementChild instanceof HTMLElement
        ? measurement.firstElementChild
        : measurement;
    measurementTextTarget.textContent = text;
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

    document.body.appendChild(measurement);
    const rect = measurement.getBoundingClientRect();
    measurement.remove();

    return {
      width: Math.ceil(rect.width),
      height: Math.ceil(rect.height),
    };
  }, []);

  const getAutoFitSize = useCallback((axis: ResizeAxis, index: number) => {
    const grid = gridRef.current;
    const state = useSpreadsheetStore.getState();
    const sheet = state.sheets[state.activeSheetId];
    if (!grid || !sheet) {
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

      const slot = grid.querySelector(`[data-row="${row}"][data-col="${col}"]`);
      if (!(slot instanceof HTMLElement)) continue;

      const content = slot.firstElementChild;
      if (!(content instanceof HTMLElement)) continue;

      const anchor = merge?.anchor ?? { row, col };
      const cell = sheet.cells[cellKey(anchor.row, anchor.col)];
      const text = formatCellValue(cell);
      if (text === "") continue;

      const naturalSize = measureNaturalCellSize(content, text);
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
    >
      {/* Corner cell */}
      <div
        className="absolute top-0 left-0 z-30 bg-gray-100 border-r border-b border-gray-300"
        style={{ width: `${ROW_HEADER_WIDTH}px`, height: `${COL_HEADER_HEIGHT}px` }}
      />

      {/* Sticky column headers */}
      <div className="sticky top-0 z-20 flex" style={{ marginLeft: `${ROW_HEADER_WIDTH}px` }}>
        <ColumnHeaderRow
          cols={cols}
          onResizeStart={handleColumnResizeStart}
          onResizeAutoFit={handleColumnResizeAutoFit}
        />
      </div>

      {/* Body: row headers + cells */}
      <div className="flex">
        <div className="sticky left-0 z-10">
          <RowHeaderColumn
            rows={rows}
            onResizeStart={handleRowResizeStart}
            onResizeAutoFit={handleRowResizeAutoFit}
          />
        </div>
        <div
          data-testid="grid-surface"
          className="relative select-none"
          onPointerDown={handlePointerDown}
          onDoubleClick={handleDoubleClick}
          style={{ touchAction: "none" }}
        >
          <CellGrid rows={rows} cols={cols} />
          <FillHandleOverlay
            preview={fillPreview}
            onHandleMouseDown={handleFillHandleMouseDown}
          />
          <ClipboardOverlay />
          <RefHighlightOverlay />
          <CellEditor />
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
  cols,
  onResizeStart,
  onResizeAutoFit,
}: {
  cols: number;
  onResizeStart: (col: number, startClientX: number, startWidth: number) => void;
  onResizeAutoFit: (col: number) => void;
}) {
  // Subscribe to column widths via a serialized key
  const widthKey = useSpreadsheetStore((s) => {
    const sheet = s.sheets[s.activeSheetId];
    return JSON.stringify(sheet?.columnWidths ?? {});
  });
  const widths = JSON.parse(widthKey) as Record<string, number>;
  const getWidth = (col: number) => widths[col] ?? DEFAULT_COL_WIDTH;

  return (
    <ColumnHeaders
      cols={cols}
      getWidth={getWidth}
      onResizeStart={onResizeStart}
      onResizeAutoFit={onResizeAutoFit}
    />
  );
});

const RowHeaderColumn = memo(function RowHeaderColumn({
  rows,
  onResizeStart,
  onResizeAutoFit,
}: {
  rows: number;
  onResizeStart: (row: number, startClientY: number, startHeight: number) => void;
  onResizeAutoFit: (row: number) => void;
}) {
  const heightKey = useSpreadsheetStore((s) => {
    const sheet = s.sheets[s.activeSheetId];
    return JSON.stringify(sheet?.rowHeights ?? {});
  });
  const heights = JSON.parse(heightKey) as Record<string, number>;

  return (
    <>
      {Array.from({ length: rows }, (_, row) => (
        <RowHeaderCell
          key={row}
          row={row}
          height={heights[row] ?? DEFAULT_ROW_HEIGHT}
          onResizeStart={onResizeStart}
          onResizeAutoFit={onResizeAutoFit}
        />
      ))}
    </>
  );
});

const CellGrid = memo(function CellGrid({ rows, cols }: { rows: number; cols: number }) {
  const colTemplate = useSpreadsheetStore((s) => {
    const sheet = s.sheets[s.activeSheetId];
    return Array.from({ length: cols }, (_, c) => `${sheet?.columnWidths[c] ?? DEFAULT_COL_WIDTH}px`).join(" ");
  });
  const rowTemplate = useSpreadsheetStore((s) => {
    const sheet = s.sheets[s.activeSheetId];
    return Array.from({ length: rows }, (_, r) => `${sheet?.rowHeights[r] ?? DEFAULT_ROW_HEIGHT}px`).join(" ");
  });

  return (
    <div
      className="grid"
      style={{
        gridTemplateColumns: colTemplate,
        gridTemplateRows: rowTemplate,
      }}
    >
      {Array.from({ length: rows }, (_, row) =>
        Array.from({ length: cols }, (_, col) => (
          <CellSlot key={`${row},${col}`} row={row} col={col} />
        )),
      )}
    </div>
  );
});

const CellSlot = memo(function CellSlot({ row, col }: { row: number; col: number }) {
  const merge = useCellMergeState(row, col);

  return (
    <div
      data-row={row}
      data-col={col}
      className="relative min-h-0 min-w-0"
      style={{
        gridColumnStart: col + 1,
        gridColumnEnd: `span ${merge.colSpan}`,
        gridRowStart: row + 1,
        gridRowEnd: `span ${merge.rowSpan}`,
        zIndex: merge.isCovered ? 0 : 1,
      }}
    >
      <CellRenderer row={row} col={col} />
    </div>
  );
});
