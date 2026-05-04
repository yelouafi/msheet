import { useCallback, useEffect, useRef, useState } from "react";
import {
  createGridCellReadContext,
  getGridCellReadModel,
} from "../store/grid-read-model";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import {
  DEFAULT_COL_WIDTH,
  DEFAULT_ROW_HEIGHT,
  MIN_ROW_HEIGHT,
  type CellData,
  type CellDisplayResolver,
} from "./spreadsheet-ui-session";
import type { GridLayoutMetrics } from "./spreadsheet-ui-layout";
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

interface UseGridResizeOptions {
  layout: GridLayoutMetrics;
  rows: number;
  cols: number;
  activeSheetId: string;
  activeSheetCellsKey: string;
  activeSheetColumnWidthsKey: string;
  activeSheetHiddenColumnsKey: string;
  activeSheetHiddenRowsKey: string;
  activeSheetMergesKey: string;
  fontVersion: number;
  resolveMeasuredDisplay: CellDisplayResolver;
}

export function useGridResize({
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
}: UseGridResizeOptions): {
  resizePreview: ResizePreview | null;
  onColumnResizeStart: (col: number, startClientX: number, startWidth: number) => void;
  onColumnResizeAutoFit: (col: number) => void;
  onRowResizeStart: (row: number, startClientY: number, startHeight: number) => void;
  onRowResizeAutoFit: (row: number) => void;
} {
  const resizeSessionRef = useRef<ResizeSession | null>(null);
  const autoExpandedRowBaseHeightsRef = useRef(new Map<string, number>());
  const [resizePreview, setResizePreview] = useState<ResizePreview | null>(null);

  const rowKey = useCallback((sheetId: string, row: number) => `${sheetId}:${row}`, []);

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

  const getRenderedCellWidth = useCallback((row: number, col: number) => {
    const bounds = getGridCellReadModel(row, col).bounds;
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

    const readContext = createGridCellReadContext();
    const fallback = axis === "column" ? DEFAULT_COL_WIDTH : DEFAULT_ROW_HEIGHT;
    const limit = axis === "column" ? rows : cols;
    let maxSize = axis === "column" ? MIN_COL_WIDTH : fallback;
    let measuredContent = false;

    for (let offset = 0; offset < limit; offset++) {
      const row = axis === "column" ? offset : index;
      const col = axis === "column" ? index : offset;
      const model = getGridCellReadModel(row, col, { context: readContext });

      if (model.isCovered) continue;

      const span = axis === "column"
        ? model.bounds.bottomRight.col - model.bounds.topLeft.col + 1
        : model.bounds.bottomRight.row - model.bounds.topLeft.row + 1;
      if (span > 1) continue;

      const cell = model.cell;
      const text = resolveMeasuredDisplay(cell).text;
      if (text === "") continue;

      const wrapStyle = getCellWrapStyle(cell);
      const availableTextWidth = Math.max(
        0,
        getRenderedCellWidth(model.anchor.row, model.anchor.col) - (CELL_PADDING_X * 2),
      );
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

    const readContext = createGridCellReadContext();

    for (let row = 0; row < rows; row++) {
      const key = rowKey(sheetId, row);
      const baseHeight =
        autoExpandedRowBaseHeightsRef.current.get(key)
        ?? sheet.rowHeights[row]
        ?? DEFAULT_ROW_HEIGHT;

      let nextHeight = baseHeight;

      for (let col = 0; col < cols; col++) {
        const model = getGridCellReadModel(row, col, { context: readContext });
        if (model.isCovered) continue;
        if (model.bounds.bottomRight.row > model.bounds.topLeft.row) continue;

        const cell = model.cell;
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

        const availableTextWidth = Math.max(
          0,
          getRenderedCellWidth(model.anchor.row, model.anchor.col) - (CELL_PADDING_X * 2),
        );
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

  const onColumnResizeStart = useCallback((col: number, startClientX: number, startWidth: number) => {
    startResizeDrag("column", col, startClientX, startWidth);
  }, [startResizeDrag]);

  const onColumnResizeAutoFit = useCallback((col: number) => {
    autoFitResize("column", col);
  }, [autoFitResize]);

  const onRowResizeStart = useCallback((row: number, startClientY: number, startHeight: number) => {
    startResizeDrag("row", row, startClientY, startHeight);
  }, [startResizeDrag]);

  const onRowResizeAutoFit = useCallback((row: number) => {
    autoFitResize("row", row);
  }, [autoFitResize]);

  return {
    resizePreview,
    onColumnResizeStart,
    onColumnResizeAutoFit,
    onRowResizeStart,
    onRowResizeAutoFit,
  };
}
