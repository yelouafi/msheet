import { memo, useCallback, useEffect, useMemo, useRef, useState } from "react";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import { buildConditionalFormatEvaluationOptions } from "../store/conditional-format-evaluation";
import { getAutofillPlan, type AutofillPlan } from "@msheet/engine/autofill";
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
import {
  COL_HEADER_HEIGHT,
  DEFAULT_COL_WIDTH,
  DEFAULT_ROW_HEIGHT,
  MIN_ROW_HEIGHT,
  ROW_HEADER_WIDTH,
} from "@msheet/engine/config";
import { SPREADSHEET_CLIPBOARD_MIME } from "@msheet/engine/clipboard";
import { getEffectiveCellData } from "@msheet/engine/conditional-formatting";
import type { CellData, SelectionState, Worksheet } from "@msheet/engine/core/types";
import { getCellAtSheetPoint, type GridLayoutMetrics, type GridWindow } from "@msheet/engine/layout";
import { getMergeInfo, normalizeBounds, type RectBounds } from "@msheet/engine/merge-model";
import { createCellDisplayResolver } from "./cell-display";
import {
  CELL_PADDING_X,
  CELL_PADDING_Y,
  getCellFontFamily,
  getCellLineHeight,
  getCellFontStyle,
  getCellFontWeight,
  getCellTextSize,
  getCellTextAlign,
  getCellTextDecorationLine,
  getCellOverflowWrap,
  getCellVerticalAlign,
  getCellWhiteSpace,
  getCellWrapStyle,
} from "./cell-text-layout";
import { useDocumentFontVersion } from "./use-document-font-version";
import { executeCopyCommand, executeCutCommand, executePasteCommand } from "./clipboard-commands";
import { isCellSelected } from "@msheet/engine/selection/selection-model";

const MIN_COL_WIDTH = 30;

type ResizeAxis = "column" | "row";

interface ResizeSession {
  axis: ResizeAxis;
  index: number;
  targetIndexes: number[];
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
  const headerDragAxis = useRef<ResizeAxis | null>(null);
  const fillPreviewRef = useRef<AutofillPlan | null>(null);
  const resizeSessionRef = useRef<ResizeSession | null>(null);
  const autoExpandedRowBaseHeightsRef = useRef(new Map<string, number>());
  const layout = useActiveSheetLayoutMetrics();
  const fontVersion = useDocumentFontVersion();
  const [fillPreview, setFillPreview] = useState<AutofillPlan | null>(null);
  const [isFillDragging, setIsFillDragging] = useState(false);
  const [resizePreview, setResizePreview] = useState<ResizePreview | null>(null);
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

  const rowKey = useCallback((sheetId: string, row: number) => `${sheetId}:${row}`, []);
  const closeContextMenu = useCallback(() => setContextMenu(null), []);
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

  const clampResizeSize = useCallback((axis: ResizeAxis, size: number) => {
    const minSize = axis === "column" ? MIN_COL_WIDTH : MIN_ROW_HEIGHT;
    return Math.max(minSize, Math.round(size));
  }, []);

  const clearAutoExpandedRow = useCallback((sheetId: string, row: number) => {
    autoExpandedRowBaseHeightsRef.current.delete(rowKey(sheetId, row));
  }, [rowKey]);

  const getResizeTargetIndexes = useCallback((axis: ResizeAxis, index: number) => {
    const { selection } = useSpreadsheetStore.getState();
    const targetIndexes = new Set<number>();

    for (const range of selection.ranges) {
      const startRow = Math.min(range.start.row, range.end.row);
      const endRow = Math.max(range.start.row, range.end.row);
      const startCol = Math.min(range.start.col, range.end.col);
      const endCol = Math.max(range.start.col, range.end.col);

      if (axis === "column") {
        if (startRow !== 0 || endRow !== rows - 1) continue;
        for (let col = startCol; col <= endCol; col++) {
          targetIndexes.add(col);
        }
        continue;
      }

      if (startCol !== 0 || endCol !== cols - 1) continue;
      for (let row = startRow; row <= endRow; row++) {
        targetIndexes.add(row);
      }
    }

    if (!targetIndexes.has(index)) {
      return [index];
    }

    return [...targetIndexes].sort((a, b) => a - b);
  }, [cols, rows]);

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
        for (const index of session.targetIndexes) {
          state.setColumnWidth(index, session.currentSize);
        }
      } else {
        for (const index of session.targetIndexes) {
          clearAutoExpandedRow(state.activeSheetId, index);
          state.setRowHeight(index, session.currentSize);
        }
      }
    }

    resizeSessionRef.current = null;
    setResizePreview(null);
  }, [clearAutoExpandedRow]);

  const startResizeDrag = useCallback(
    (axis: ResizeAxis, index: number, startClientPos: number, startSize: number) => {
      const initialSize = clampResizeSize(axis, startSize);
      const targetIndexes = getResizeTargetIndexes(axis, index);
      resizeSessionRef.current = {
        axis,
        index,
        targetIndexes,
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
    [clampResizeSize, getResizeTargetIndexes],
  );

  const handleColumnResizeStart = useCallback((col: number, startClientX: number, startWidth: number) => {
    startResizeDrag("column", col, startClientX, startWidth);
  }, [startResizeDrag]);

  const handleRowResizeStart = useCallback((row: number, startClientY: number, startHeight: number) => {
    startResizeDrag("row", row, startClientY, startHeight);
  }, [startResizeDrag]);

  const getRenderedCellWidth = useCallback((sheet: Worksheet, row: number, col: number) => {
    const merge = getMergeInfo(sheet, { row, col });
    const bounds = merge
      ? normalizeBounds(merge.region)
      : { topLeft: { row, col }, bottomRight: { row, col } };
    const left = layout.columnBoundaries[bounds.topLeft.col] ?? 0;
    const right = layout.columnBoundaries[bounds.bottomRight.col + 1] ?? left + DEFAULT_COL_WIDTH;
    return Math.max(0, right - left);
  }, [layout.columnBoundaries]);

  const measureCellTextSize = useCallback((
    cell: CellData | undefined,
    text: string,
    options: {
      availableTextWidth?: number | null;
      wrapStyle?: ReturnType<typeof getCellWrapStyle>;
    } = {},
  ): MeasuredSize | null => {
    const measurement = document.createElement("div");
    measurement.dataset.autofitMeasure = "true";
    const align = getCellTextAlign(cell);
    const verticalAlign = getCellVerticalAlign(cell);
    const wrapStyle = options.wrapStyle ?? getCellWrapStyle(cell);
    const availableTextWidth = options.availableTextWidth ?? null;
    const shouldWrap = wrapStyle === "wrap" && availableTextWidth !== null;
    measurement.dataset.wrapStyle = wrapStyle;
    if (availableTextWidth !== null) {
      measurement.dataset.availableWidth = String(availableTextWidth);
    }
    measurement.style.justifyContent =
      align === "center" ? "center" : align === "right" ? "flex-end" : "flex-start";
    measurement.style.fontFamily = getCellFontFamily(cell);
    measurement.style.fontSize = `${getCellTextSize(cell)}px`;
    measurement.style.lineHeight = `${getCellLineHeight(cell)}px`;
    measurement.style.fontWeight = `${getCellFontWeight(cell)}`;
    measurement.style.fontStyle = getCellFontStyle(cell);
    measurement.style.textDecorationLine = getCellTextDecorationLine(cell);
    measurement.style.color = cell?.format?.textColor ?? "inherit";
    measurement.style.backgroundColor = cell?.format?.bgColor ?? "white";
    measurement.style.position = "fixed";
    measurement.style.left = "-99999px";
    measurement.style.top = "0";
    measurement.style.width = shouldWrap ? `${Math.max(0, availableTextWidth)}px` : "max-content";
    measurement.style.minWidth = "0";
    measurement.style.maxWidth = shouldWrap ? `${Math.max(0, availableTextWidth)}px` : "none";
    measurement.style.height = "auto";
    measurement.style.minHeight = "0";
    measurement.style.maxHeight = "none";
    measurement.style.overflow = "visible";
    measurement.style.visibility = "hidden";
    measurement.style.pointerEvents = "none";
    measurement.style.boxShadow = "none";
    measurement.style.display = "inline-flex";
    measurement.style.flex = "none";
    measurement.style.alignItems =
      verticalAlign === "top" ? "flex-start" : verticalAlign === "bottom" ? "flex-end" : "center";
    measurement.style.paddingLeft = `${CELL_PADDING_X}px`;
    measurement.style.paddingRight = `${CELL_PADDING_X}px`;
    measurement.style.paddingTop = `${CELL_PADDING_Y}px`;
    measurement.style.paddingBottom = `${CELL_PADDING_Y}px`;

    const inner = document.createElement("div");
    inner.style.width = shouldWrap ? "100%" : "max-content";
    inner.style.whiteSpace = getCellWhiteSpace(wrapStyle);
    inner.style.overflowWrap = getCellOverflowWrap(wrapStyle);
    inner.style.lineHeight = `${getCellLineHeight(cell)}px`;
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

    const conditionalFormatOptions = buildConditionalFormatEvaluationOptions(state);
    const fallback = axis === "column" ? DEFAULT_COL_WIDTH : DEFAULT_ROW_HEIGHT;
    const limit = axis === "column" ? rows : cols;
    let maxSize = axis === "column" ? MIN_COL_WIDTH : fallback;
    let measuredContent = false;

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
      const cell = getEffectiveCellData(sheet, anchor, conditionalFormatOptions);
      const text = resolveMeasuredDisplay(cell).text;
      if (text === "") continue;

      const wrapStyle = getCellWrapStyle(cell);
      const availableTextWidth = Math.max(0, getRenderedCellWidth(sheet, anchor.row, anchor.col) - (CELL_PADDING_X * 2));
      const naturalSize = measureCellTextSize(cell, text, axis === "column"
        ? { wrapStyle: "overflow" }
        : { availableTextWidth, wrapStyle });
      if (!naturalSize) continue;

      measuredContent = true;
      maxSize = Math.max(maxSize, axis === "column" ? naturalSize.width : naturalSize.height);
    }

    return clampResizeSize(axis, measuredContent ? maxSize : fallback);
  }, [clampResizeSize, cols, getRenderedCellWidth, measureCellTextSize, resolveMeasuredDisplay, rows]);

  const autoFitResize = useCallback((axis: ResizeAxis, index: number) => {
    finishResizeDrag(false);

    const targetIndexes = getResizeTargetIndexes(axis, index);
    const state = useSpreadsheetStore.getState();
    if (axis === "column") {
      for (const targetIndex of targetIndexes) {
        state.setColumnWidth(targetIndex, getAutoFitSize(axis, targetIndex));
      }
    } else {
      for (const targetIndex of targetIndexes) {
        clearAutoExpandedRow(state.activeSheetId, targetIndex);
        state.setRowHeight(targetIndex, getAutoFitSize(axis, targetIndex));
      }
    }
  }, [clearAutoExpandedRow, finishResizeDrag, getAutoFitSize, getResizeTargetIndexes]);

  const recomputeAutoExpandedRowHeights = useCallback((sheetId: string) => {
    const state = useSpreadsheetStore.getState();
    if (state.activeSheetId !== sheetId) return;

    const sheet = state.sheets[sheetId];
    if (!sheet) return;

    const conditionalFormatOptions = buildConditionalFormatEvaluationOptions(state);

    for (let row = 0; row < rows; row++) {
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
        const cell = getEffectiveCellData(sheet, anchor, conditionalFormatOptions);
        const text = resolveMeasuredDisplay(cell).text;
        if (text === "") continue;

        const wrapStyle = getCellWrapStyle(cell);
        if (wrapStyle !== "wrap") {
          const lineHeight = getCellLineHeight(cell);
          const lineCount = Math.max(1, text.split(/\r?\n/).length);
          const minSingleLineHeight = lineHeight + (CELL_PADDING_Y * 2);
          const requiredHeight = Math.max(
            baseHeight + ((lineCount - 1) * lineHeight),
            minSingleLineHeight,
          );
          nextHeight = Math.max(nextHeight, requiredHeight);
          continue;
        }

        const availableTextWidth = Math.max(0, getRenderedCellWidth(sheet, anchor.row, anchor.col) - (CELL_PADDING_X * 2));
        const measuredSize = measureCellTextSize(cell, text, {
          availableTextWidth,
          wrapStyle,
        });
        if (!measuredSize) continue;
        nextHeight = Math.max(nextHeight, measuredSize.height);
      }

      if (nextHeight > baseHeight) {
        autoExpandedRowBaseHeightsRef.current.set(key, baseHeight);
        if ((sheet.rowHeights[row] ?? DEFAULT_ROW_HEIGHT) !== nextHeight) {
          state.setRowHeight(row, nextHeight);
        }
        continue;
      }

      autoExpandedRowBaseHeightsRef.current.delete(key);
      if ((sheet.rowHeights[row] ?? DEFAULT_ROW_HEIGHT) !== baseHeight) {
        state.setRowHeight(row, baseHeight);
      }
    }
  }, [cols, getRenderedCellWidth, measureCellTextSize, resolveMeasuredDisplay, rowKey, rows]);

  const handleColumnResizeAutoFit = useCallback((col: number) => {
    autoFitResize("column", col);
  }, [autoFitResize]);

  const handleRowResizeAutoFit = useCallback((row: number) => {
    autoFitResize("row", row);
  }, [autoFitResize]);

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

    if (!isCellSelected(state.selection, coord.row, coord.col)) {
      state.setActiveCell(coord);
    }

    state.focusGrid();
    gridRef.current?.focus();
    setContextMenu({ x: e.clientX, y: e.clientY, kind });
  }, [cols, getCellFromPoint, rows]);

  const handleKeyDown = useCallback(
    (e: React.KeyboardEvent) => {
      if (gridRef.current && e.target instanceof Node && !gridRef.current.contains(e.target)) {
        return;
      }

      closeContextMenu();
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
    [closeContextMenu],
  );

  const handleCopy = useCallback((e: React.ClipboardEvent<HTMLDivElement>) => {
    closeContextMenu();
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
  }, [closeContextMenu]);

  const handleCut = useCallback((e: React.ClipboardEvent<HTMLDivElement>) => {
    closeContextMenu();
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
  }, [closeContextMenu]);

  const handlePaste = useCallback((e: React.ClipboardEvent<HTMLDivElement>) => {
    closeContextMenu();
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
  }, [closeContextMenu]);

  // Refocus grid when editing ends
  const editingCell = useSpreadsheetStore((s) => s.editingCell);
  useEffect(() => {
    if (editingCell) return;
    gridRef.current?.focus();
  }, [editingCell]);

  useEffect(() => {
    requestAnimationFrame(() => {
      recomputeAutoExpandedRowHeights(activeSheetId);
    });
  }, [
    activeSheetCellsKey,
    activeSheetColumnWidthsKey,
    activeSheetHiddenColumnsKey,
    activeSheetHiddenRowsKey,
    activeSheetId,
    activeSheetMergesKey,
    fontVersion,
    recomputeAutoExpandedRowHeights,
  ]);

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
      onKeyDown={handleKeyDown}
      onCopy={handleCopy}
      onCut={handleCut}
      onPaste={handlePaste}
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
              onClearContent={() => useSpreadsheetStore.getState().clearSelectedCells()}
              onClearFormatting={() => useSpreadsheetStore.getState().clearSelectedFormatting()}
              onClearAll={() => useSpreadsheetStore.getState().clearSelectedAll()}
              onCreateFilter={() => useSpreadsheetStore.getState().createRangeFilterFromSelection()}
              onFilterByCellValue={() => useSpreadsheetStore.getState().filterBySelectedCellValue()}
              onClearFilter={() => useSpreadsheetStore.getState().clearRangeFilters()}
              onCopy={() => executeCopyCommand(useSpreadsheetStore.getState())}
              onCut={() => executeCutCommand(useSpreadsheetStore.getState())}
              onPaste={() => executePasteCommand(useSpreadsheetStore.getState())}
              onPasteSpecial={(mode) => useSpreadsheetStore.getState().pasteSpecial(mode)}
              onHideRows={() => useSpreadsheetStore.getState().hideRows()}
              onShowHiddenRows={() => useSpreadsheetStore.getState().showHiddenRows()}
              onInsertRowsAbove={() => useSpreadsheetStore.getState().insertRowsAbove()}
              onInsertRowsBelow={() => useSpreadsheetStore.getState().insertRowsBelow()}
              onDeleteRows={() => useSpreadsheetStore.getState().deleteRows()}
              onHideColumns={() => useSpreadsheetStore.getState().hideColumns()}
              onShowHiddenColumns={() => useSpreadsheetStore.getState().showHiddenColumns()}
              onInsertColumnsLeft={() => useSpreadsheetStore.getState().insertColumnsLeft()}
              onInsertColumnsRight={() => useSpreadsheetStore.getState().insertColumnsRight()}
              onDeleteColumns={() => useSpreadsheetStore.getState().deleteColumns()}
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
