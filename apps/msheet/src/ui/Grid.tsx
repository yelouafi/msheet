import { memo, useCallback, useEffect, useMemo, useRef, useState } from "react";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import {
  getGridAutofillPlan,
  isGridCellSelected,
} from "../store/grid-read-model";
import { BorderOverlay } from "./BorderOverlay";
import { CellEditor } from "./CellEditor";
import { ClipboardOverlay } from "./ClipboardOverlay";
import { FillHandleOverlay } from "./FillHandleOverlay";
import { FilterHeaderOverlay } from "./FilterHeaderOverlay";
import { RefHighlightOverlay } from "./RefHighlightOverlay";
import { GridContextMenu, type GridContextMenuKind } from "./GridContextMenu";
import { ColumnHeaderCanvas, CornerHeaderCanvas, RowHeaderCanvas } from "./HeaderCanvas";
import { SheetCanvas } from "./SheetCanvas";
import { ColumnHeaderCell } from "./ColumnHeader";
import { RowHeaderCell } from "./RowHeader";
import { getCellFromClientPoint, useActiveSheetLayoutMetrics } from "./layout/sheet-layout";
import { useGridWindow } from "./layout/use-grid-window";
import { COL_HEADER_HEIGHT, ROW_HEADER_WIDTH } from "./layout/grid-constants";
import {
  createCellDisplayResolver,
  normalizeBounds,
  type AutofillPlan,
  type RectBounds,
  type SelectionState,
} from "./spreadsheet-ui-session";
import { getCellAtSheetPoint, type GridLayoutMetrics, type GridWindow } from "./spreadsheet-ui-layout";
import { useDocumentFontVersion } from "./use-document-font-version";
import { useGridContextMenuCommands } from "./use-grid-context-menu-commands";
import { useGridKeyboardClipboardHandlers } from "./use-grid-keyboard-clipboard-handlers";
import { useGridResize } from "./use-grid-resize";

type HeaderDragAxis = "column" | "row";

interface GridContextMenuState {
  x: number;
  y: number;
  kind: GridContextMenuKind;
}

function isWholeRowSelected(selection: SelectionState, row: number, cols: number): boolean {
  return selection.ranges.some((range) => {
    const bounds = normalizeBounds(range);
    return (
      bounds.topLeft.col === 0
      && bounds.bottomRight.col === cols - 1
      && row >= bounds.topLeft.row
      && row <= bounds.bottomRight.row
    );
  });
}

function isWholeColumnSelected(selection: SelectionState, col: number, rows: number): boolean {
  return selection.ranges.some((range) => {
    const bounds = normalizeBounds(range);
    return (
      bounds.topLeft.row === 0
      && bounds.bottomRight.row === rows - 1
      && col >= bounds.topLeft.col
      && col <= bounds.bottomRight.col
    );
  });
}

function getCellContextMenuKind(
  selection: SelectionState,
  coord: { row: number; col: number },
  rows: number,
  cols: number,
): GridContextMenuKind {
  const wholeRowSelected = isWholeRowSelected(selection, coord.row, cols);
  const wholeColumnSelected = isWholeColumnSelected(selection, coord.col, rows);

  if (wholeRowSelected && !wholeColumnSelected) {
    return "row";
  }

  if (wholeColumnSelected && !wholeRowSelected) {
    return "column";
  }

  return "cell";
}

function getWholeRowSelectionBounds(
  selection: SelectionState,
  cols: number,
): RectBounds | null {
  if (selection.ranges.length !== 1) return null;

  const bounds = normalizeBounds(selection.ranges[0]);
  return bounds.topLeft.col === 0 && bounds.bottomRight.col === cols - 1
    ? bounds
    : null;
}

function getWholeColumnSelectionBounds(
  selection: SelectionState,
  rows: number,
): RectBounds | null {
  if (selection.ranges.length !== 1) return null;

  const bounds = normalizeBounds(selection.ranges[0]);
  return bounds.topLeft.row === 0 && bounds.bottomRight.row === rows - 1
    ? bounds
    : null;
}

function countVisibleAxisEntries(
  hiddenMap: Record<number, boolean>,
  start: number,
  end: number,
): number {
  let visible = 0;
  for (let index = start; index <= end; index += 1) {
    if (!hiddenMap[index]) {
      visible += 1;
    }
  }
  return visible;
}

function canHideAxisSelection(
  hiddenMap: Record<number, boolean>,
  start: number,
  end: number,
  total: number,
): boolean {
  const visibleInSelection = countVisibleAxisEntries(hiddenMap, start, end);
  const visibleTotal = total - Object.keys(hiddenMap).length;
  return visibleInSelection > 0 && visibleTotal - visibleInSelection > 0;
}

function hasAdjacentHiddenAxisEntries(
  hiddenMap: Record<number, boolean>,
  start: number,
  end: number,
  total: number,
): boolean {
  return (start > 0 && !!hiddenMap[start - 1]) || (end < total - 1 && !!hiddenMap[end + 1]);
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
  const headerDragAxis = useRef<HeaderDragAxis | null>(null);
  const fillPreviewRef = useRef<AutofillPlan | null>(null);
  const layout = useActiveSheetLayoutMetrics();
  const fontVersion = useDocumentFontVersion();
  const [fillPreview, setFillPreview] = useState<AutofillPlan | null>(null);
  const [isFillDragging, setIsFillDragging] = useState(false);
  const [contextMenu, setContextMenu] = useState<GridContextMenuState | null>(null);
  const activeSheetId = useSpreadsheetStore((s) => s.activeSheetId);
  const locale = useSpreadsheetStore((s) => s.locale);
  const functionLanguage = useSpreadsheetStore((s) => s.functionLanguage);
  const dateOrderPreference = useSpreadsheetStore((s) => s.dateOrderPreference);
  const decimalSeparator = useSpreadsheetStore((s) => s.decimalSeparator);
  const thousandsSeparator = useSpreadsheetStore((s) => s.thousandsSeparator);
  const clipboard = useSpreadsheetStore((s) => s.clipboard);
  const clipboardMode = useSpreadsheetStore((s) => s.clipboardMode);
  const selection = useSpreadsheetStore((s) => s.selection);
  const canCreateFilter = useSpreadsheetStore((s) => s.canCreateRangeFilter());
  const canFilterByCellValue = useSpreadsheetStore((s) => s.canFilterBySelectedCellValue());
  const canClearFilter = useSpreadsheetStore((s) => s.canClearRangeFilters());
  const activeSheetCellsKey = useSpreadsheetStore((s) =>
    JSON.stringify(s.sheets[s.activeSheetId]?.cells ?? {}),
  );
  const activeSheetColumnWidthsKey = useSpreadsheetStore((s) =>
    JSON.stringify(s.sheets[s.activeSheetId]?.columnWidths ?? {}),
  );
  const activeSheetHiddenColumnsKey = useSpreadsheetStore((s) =>
    JSON.stringify(s.sheets[s.activeSheetId]?.hiddenColumns ?? {}),
  );
  const activeSheetHiddenRowsKey = useSpreadsheetStore((s) =>
    JSON.stringify(s.sheets[s.activeSheetId]?.hiddenRows ?? {}),
  );
  const activeSheetMergesKey = useSpreadsheetStore((s) =>
    JSON.stringify(s.sheets[s.activeSheetId]?.merges ?? {}),
  );
  const hiddenColumns = useMemo(
    () => JSON.parse(activeSheetHiddenColumnsKey) as Record<number, boolean>,
    [activeSheetHiddenColumnsKey],
  );
  const hiddenRows = useMemo(
    () => JSON.parse(activeSheetHiddenRowsKey) as Record<number, boolean>,
    [activeSheetHiddenRowsKey],
  );
  const resolveMeasuredDisplay = useMemo(
    () => createCellDisplayResolver(
      locale,
      dateOrderPreference,
      decimalSeparator,
      thousandsSeparator,
      functionLanguage,
    ),
    [
      activeSheetCellsKey,
      activeSheetId,
      dateOrderPreference,
      decimalSeparator,
      functionLanguage,
      locale,
      thousandsSeparator,
    ],
  );

  const closeContextMenu = useCallback(() => setContextMenu(null), []);
  const contextMenuCommands = useGridContextMenuCommands();
  const gridKeyboardClipboardHandlers = useGridKeyboardClipboardHandlers({
    gridRef,
    onCloseContextMenu: closeContextMenu,
  });
  const {
    resizePreview,
    onColumnResizeStart: handleColumnResizeStart,
    onColumnResizeAutoFit: handleColumnResizeAutoFit,
    onRowResizeStart: handleRowResizeStart,
    onRowResizeAutoFit: handleRowResizeAutoFit,
  } = useGridResize({
    layout,
    rows,
    cols,
    activeSheetId,
    activeSheetCellsKey,
    activeSheetColumnWidthsKey,
    activeSheetHiddenColumnsKey,
    activeSheetHiddenRowsKey,
    activeSheetMergesKey,
    fontVersion,
    resolveMeasuredDisplay,
  });
  const canStructuralEdit = selection.ranges.length === 1;
  const rowSelectionBounds = useMemo(
    () => getWholeRowSelectionBounds(selection, cols),
    [cols, selection],
  );
  const columnSelectionBounds = useMemo(
    () => getWholeColumnSelectionBounds(selection, rows),
    [rows, selection],
  );
  const canHideRows = useMemo(
    () => rowSelectionBounds
      ? canHideAxisSelection(
          hiddenRows,
          rowSelectionBounds.topLeft.row,
          rowSelectionBounds.bottomRight.row,
          rows,
        )
      : false,
    [hiddenRows, rowSelectionBounds, rows],
  );
  const canShowHiddenRows = useMemo(
    () => rowSelectionBounds
      ? hasAdjacentHiddenAxisEntries(
          hiddenRows,
          rowSelectionBounds.topLeft.row,
          rowSelectionBounds.bottomRight.row,
          rows,
        )
      : false,
    [hiddenRows, rowSelectionBounds, rows],
  );
  const canHideColumns = useMemo(
    () => columnSelectionBounds
      ? canHideAxisSelection(
          hiddenColumns,
          columnSelectionBounds.topLeft.col,
          columnSelectionBounds.bottomRight.col,
          cols,
        )
      : false,
    [cols, columnSelectionBounds, hiddenColumns],
  );
  const canShowHiddenColumns = useMemo(
    () => columnSelectionBounds
      ? hasAdjacentHiddenAxisEntries(
          hiddenColumns,
          columnSelectionBounds.topLeft.col,
          columnSelectionBounds.bottomRight.col,
          cols,
        )
      : false,
    [cols, columnSelectionBounds, hiddenColumns],
  );

  const { viewport, visibleWindow, handleScroll: handleGridScroll } = useGridWindow({
    gridRef,
    layout,
    rows,
    cols,
  });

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

  const getColumnHeaderFromPoint = useCallback((clientX: number, clampToGrid: boolean = false) => {
    const grid = gridRef.current;
    if (!grid) return null;

    const rect = grid.getBoundingClientRect();
    const x = clientX - rect.left - ROW_HEADER_WIDTH + grid.scrollLeft;
    return getCellAtSheetPoint(layout, x, 0, clampToGrid)?.col ?? null;
  }, [layout]);

  const getRowHeaderFromPoint = useCallback((clientY: number, clampToGrid: boolean = false) => {
    const grid = gridRef.current;
    if (!grid) return null;

    const rect = grid.getBoundingClientRect();
    const y = clientY - rect.top - COL_HEADER_HEIGHT + grid.scrollTop;
    return getCellAtSheetPoint(layout, 0, y, clampToGrid)?.row ?? null;
  }, [layout]);

  const updateFillPreview = useCallback((nextPlan: AutofillPlan | null) => {
    fillPreviewRef.current = nextPlan;
    setFillPreview(nextPlan);
  }, []);

  const selectColumnHeader = useCallback((col: number, shift: boolean, additive: boolean) => {
    const state = useSpreadsheetStore.getState();
    if (state.isFormulaMode()) return false;

    if (state.editingCell) {
      state.commitEdit();
    }

    const nextState = useSpreadsheetStore.getState();
    if (shift) {
      const anchorCol = nextState.selection.activeCell.col;
      nextState.setSelection(
        { row: 0, col: anchorCol },
        { row: rows - 1, col },
      );
    } else if (additive) {
      nextState.addSelectionRange(
        { row: 0, col },
        { row: rows - 1, col },
      );
    } else {
      nextState.setSelection(
        { row: 0, col },
        { row: rows - 1, col },
      );
    }
    nextState.focusGrid();
    gridRef.current?.focus();
    return true;
  }, [rows]);

  const selectRowHeader = useCallback((row: number, shift: boolean, additive: boolean) => {
    const state = useSpreadsheetStore.getState();
    if (state.isFormulaMode()) return false;

    if (state.editingCell) {
      state.commitEdit();
    }

    const nextState = useSpreadsheetStore.getState();
    if (shift) {
      const anchorRow = nextState.selection.activeCell.row;
      nextState.setSelection(
        { row: anchorRow, col: 0 },
        { row, col: cols - 1 },
      );
    } else if (additive) {
      nextState.addSelectionRange(
        { row, col: 0 },
        { row, col: cols - 1 },
      );
    } else {
      nextState.setSelection(
        { row, col: 0 },
        { row, col: cols - 1 },
      );
    }
    nextState.focusGrid();
    gridRef.current?.focus();
    return true;
  }, [cols]);

  const extendColumnHeaderSelection = useCallback((col: number) => {
    const state = useSpreadsheetStore.getState();
    state.extendSelection({ row: rows - 1, col });
    state.focusGrid();
    gridRef.current?.focus();
  }, [rows]);

  const extendRowHeaderSelection = useCallback((row: number) => {
    const state = useSpreadsheetStore.getState();
    state.extendSelection({ row, col: cols - 1 });
    state.focusGrid();
    gridRef.current?.focus();
  }, [cols]);

  const handleColumnHeaderSelect = useCallback((col: number, shift: boolean, additive: boolean) => {
    if (!selectColumnHeader(col, shift, additive)) return;
    headerDragAxis.current = "column";
  }, [selectColumnHeader]);

  const handleRowHeaderSelect = useCallback((row: number, shift: boolean, additive: boolean) => {
    if (!selectRowHeader(row, shift, additive)) return;
    headerDragAxis.current = "row";
  }, [selectRowHeader]);

  const handleColumnHeaderContextMenu = useCallback((col: number, event: React.MouseEvent<HTMLDivElement>) => {
    event.preventDefault();

    const state = useSpreadsheetStore.getState();
    if (state.editingCell || state.isFormulaMode()) {
      return;
    }

    if (!isWholeColumnSelected(state.selection, col, rows)) {
      if (!selectColumnHeader(col, false, false)) return;
    } else {
      state.focusGrid();
      gridRef.current?.focus();
    }

    setContextMenu({ x: event.clientX, y: event.clientY, kind: "column" });
  }, [rows, selectColumnHeader]);

  const handleRowHeaderContextMenu = useCallback((row: number, event: React.MouseEvent<HTMLDivElement>) => {
    event.preventDefault();

    const state = useSpreadsheetStore.getState();
    if (state.editingCell || state.isFormulaMode()) {
      return;
    }

    if (!isWholeRowSelected(state.selection, row, cols)) {
      if (!selectRowHeader(row, false, false)) return;
    } else {
      state.focusGrid();
      gridRef.current?.focus();
    }

    setContextMenu({ x: event.clientX, y: event.clientY, kind: "row" });
  }, [cols, selectRowHeader]);

  const handleCornerHeaderMouseDown = useCallback((e: React.MouseEvent<HTMLDivElement>) => {
    if (e.button !== 0) return;

    e.preventDefault();
    headerDragAxis.current = null;

    const state = useSpreadsheetStore.getState();
    if (state.isFormulaMode()) return;

    if (state.editingCell) {
      state.commitEdit();
    }

    const nextState = useSpreadsheetStore.getState();
    nextState.setSelection(
      { row: 0, col: 0 },
      { row: rows - 1, col: cols - 1 },
    );
    nextState.focusGrid();
    gridRef.current?.focus();
  }, [cols, rows]);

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
      closeContextMenu();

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
      state.pointerDownOnCell(coord, e.shiftKey, e.metaKey || e.ctrlKey);

      const nextState = useSpreadsheetStore.getState();
      if (nextState.pointerMode === "formulaRef") {
        e.stopPropagation();
        restoreEditorFocus(activeEditor);
      } else {
        gridRef.current?.focus();
      }

      isDragging.current = true;
    },
    [closeContextMenu, getCellFromPoint],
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
    const clearHeaderDrag = () => {
      headerDragAxis.current = null;
    };

    const handleWindowMouseMove = (event: MouseEvent) => {
      const axis = headerDragAxis.current;
      if (!axis) return;

      if ((event.buttons & 1) !== 1) {
        clearHeaderDrag();
        return;
      }

      if (axis === "column") {
        const col = getColumnHeaderFromPoint(event.clientX, true);
        if (col !== null) {
          extendColumnHeaderSelection(col);
        }
        return;
      }

      const row = getRowHeaderFromPoint(event.clientY, true);
      if (row !== null) {
        extendRowHeaderSelection(row);
      }
    };

    document.addEventListener("mousemove", handleWindowMouseMove);
    document.addEventListener("mouseup", clearHeaderDrag);
    window.addEventListener("blur", clearHeaderDrag);

    return () => {
      document.removeEventListener("mousemove", handleWindowMouseMove);
      document.removeEventListener("mouseup", clearHeaderDrag);
      window.removeEventListener("blur", clearHeaderDrag);
    };
  }, [
    extendColumnHeaderSelection,
    extendRowHeaderSelection,
    getColumnHeaderFromPoint,
    getRowHeaderFromPoint,
  ]);

  useEffect(() => {
    if (!isFillDragging) return;

    const handleWindowMouseMove = (event: MouseEvent) => {
      const coord = getCellFromPoint(event.clientX, event.clientY, true);
      if (!coord) return;
      const plan = getGridAutofillPlan(coord);
      updateFillPreview(plan);
    };

    const stopFillDrag = (commit: boolean, event?: MouseEvent) => {
      if (commit && event) {
        const coord = getCellFromPoint(event.clientX, event.clientY, true);
        const plan = coord
          ? getGridAutofillPlan(coord)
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

  const handleDoubleClick = useCallback(
    (e: React.MouseEvent) => {
      closeContextMenu();
      const coord = getCellFromPoint(e.clientX, e.clientY);
      if (!coord) return;
      useSpreadsheetStore.getState().doubleClickCell(coord);
    },
    [closeContextMenu, getCellFromPoint],
  );

  const handleContextMenu = useCallback((e: React.MouseEvent<HTMLDivElement>) => {
    const state = useSpreadsheetStore.getState();
    if (state.editingCell || state.isFormulaMode()) {
      return;
    }

    const coord = getCellFromPoint(e.clientX, e.clientY);
    if (!coord) return;

    e.preventDefault();
    const kind = getCellContextMenuKind(state.selection, coord, rows, cols);

    if (!isGridCellSelected(coord.row, coord.col)) {
      state.setActiveCell(coord);
    }

    state.focusGrid();
    gridRef.current?.focus();
    setContextMenu({ x: e.clientX, y: e.clientY, kind });
  }, [cols, getCellFromPoint, rows]);

  // Refocus grid when editing ends
  const editingCell = useSpreadsheetStore((s) => s.editingCell);
  useEffect(() => {
    if (editingCell) return;
    gridRef.current?.focus();
  }, [editingCell]);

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
      data-testid="grid-root"
      className="min-w-0 flex-1 overflow-auto outline-none relative select-none"
      tabIndex={0}
      onKeyDown={gridKeyboardClipboardHandlers.onKeyDown}
      onCopy={gridKeyboardClipboardHandlers.onCopy}
      onCut={gridKeyboardClipboardHandlers.onCut}
      onPaste={gridKeyboardClipboardHandlers.onPaste}
      onScroll={handleGridScroll}
    >
      {/* Corner cell */}
      <CornerHeaderCanvas />
      <div
        data-testid="corner-header-hitbox"
        aria-label="Select all cells"
        className="absolute top-0 left-0 z-40 cursor-pointer"
        style={{
          width: `${ROW_HEADER_WIDTH}px`,
          height: `${COL_HEADER_HEIGHT}px`,
        }}
        onMouseDown={handleCornerHeaderMouseDown}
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
          viewport={viewport}
          window={visibleWindow}
          onResizeStart={handleColumnResizeStart}
          onResizeAutoFit={handleColumnResizeAutoFit}
          onSelect={handleColumnHeaderSelect}
          onContextMenu={handleColumnHeaderContextMenu}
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
            viewport={viewport}
            window={visibleWindow}
            onResizeStart={handleRowResizeStart}
            onResizeAutoFit={handleRowResizeAutoFit}
            onSelect={handleRowHeaderSelect}
            onContextMenu={handleRowHeaderContextMenu}
          />
        </div>
        <div
          data-testid="grid-surface"
          className="relative shrink-0 select-none"
          onPointerDown={handlePointerDown}
          onDoubleClick={handleDoubleClick}
          onContextMenu={handleContextMenu}
          style={{
            touchAction: "none",
            width: `${layout.width}px`,
            height: `${layout.height}px`,
          }}
        >
          <SheetCanvas
            layout={layout}
            viewport={viewport}
            visibleWindow={visibleWindow}
            fontVersion={fontVersion}
          />
          <FilterHeaderOverlay
            layout={layout}
            visibleWindow={visibleWindow}
            resolveDisplayText={(cell) => resolveMeasuredDisplay(cell).text}
          />
          <BorderOverlay layout={layout} />
          <FillHandleOverlay
            layout={layout}
            preview={fillPreview}
            onHandleMouseDown={handleFillHandleMouseDown}
          />
          <ClipboardOverlay layout={layout} />
          <RefHighlightOverlay layout={layout} />
          <CellEditor layout={layout} />
          {contextMenu ? (
            <GridContextMenu
              x={contextMenu.x}
              y={contextMenu.y}
              kind={contextMenu.kind}
              canPasteSpecial={!!clipboard && !!clipboardMode}
              canStructuralEdit={canStructuralEdit}
              canHideRows={canHideRows}
              canShowHiddenRows={canShowHiddenRows}
              canHideColumns={canHideColumns}
              canShowHiddenColumns={canShowHiddenColumns}
              canCreateFilter={canCreateFilter}
              canFilterByCellValue={canFilterByCellValue}
              canClearFilter={canClearFilter}
              onClose={closeContextMenu}
              {...contextMenuCommands}
            />
          ) : null}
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
  viewport,
  window,
  onResizeStart,
  onResizeAutoFit,
  onSelect,
  onContextMenu,
}: {
  layout: GridLayoutMetrics;
  viewport: {
    scrollLeft: number;
    scrollTop: number;
    width: number;
    height: number;
  };
  window: GridWindow;
  onResizeStart: (col: number, startClientX: number, startWidth: number) => void;
  onResizeAutoFit: (col: number) => void;
  onSelect: (col: number, shift: boolean, additive: boolean) => void;
  onContextMenu: (col: number, event: React.MouseEvent<HTMLDivElement>) => void;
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
      <ColumnHeaderCanvas layout={layout} viewport={viewport} visibleWindow={window} />
      {columns.map((col) => {
        const left = layout.columnBoundaries[col] ?? 0;
        const right = layout.columnBoundaries[col + 1] ?? left;
        if (right <= left) return null;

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
              onSelect={onSelect}
              onContextMenu={onContextMenu}
              canvasOnly
            />
          </div>
        );
      })}
    </div>
  );
});

const RowHeaderColumn = memo(function RowHeaderColumn({
  layout,
  viewport,
  window,
  onResizeStart,
  onResizeAutoFit,
  onSelect,
  onContextMenu,
}: {
  layout: GridLayoutMetrics;
  viewport: {
    scrollLeft: number;
    scrollTop: number;
    width: number;
    height: number;
  };
  window: GridWindow;
  onResizeStart: (row: number, startClientY: number, startHeight: number) => void;
  onResizeAutoFit: (row: number) => void;
  onSelect: (row: number, shift: boolean, additive: boolean) => void;
  onContextMenu: (row: number, event: React.MouseEvent<HTMLDivElement>) => void;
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
      <RowHeaderCanvas layout={layout} viewport={viewport} visibleWindow={window} />
      {rows.map((row) => {
        const top = layout.rowBoundaries[row] ?? 0;
        const bottom = layout.rowBoundaries[row + 1] ?? top;
        if (bottom <= top) return null;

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
              onSelect={onSelect}
              onContextMenu={onContextMenu}
              canvasOnly
            />
          </div>
        );
      })}
    </div>
  );
});
