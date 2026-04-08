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
  const [fillPreview, setFillPreview] = useState<AutofillPlan | null>(null);
  const [isFillDragging, setIsFillDragging] = useState(false);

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
  useEffect(() => {
    if (!editingCell) {
      gridRef.current?.focus();
    }
  }, [editingCell]);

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
        <ColumnHeaderRow cols={cols} />
      </div>

      {/* Body: row headers + cells */}
      <div className="flex">
        <div className="sticky left-0 z-10">
          <RowHeaderColumn rows={rows} />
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
    </div>
  );
}

const ColumnHeaderRow = memo(function ColumnHeaderRow({ cols }: { cols: number }) {
  // Subscribe to column widths via a serialized key
  const widthKey = useSpreadsheetStore((s) => {
    const sheet = s.sheets[s.activeSheetId];
    return JSON.stringify(sheet?.columnWidths ?? {});
  });
  const widths = JSON.parse(widthKey) as Record<string, number>;
  const getWidth = (col: number) => widths[col] ?? DEFAULT_COL_WIDTH;

  return <ColumnHeaders cols={cols} getWidth={getWidth} />;
});

const RowHeaderColumn = memo(function RowHeaderColumn({ rows }: { rows: number }) {
  const heightKey = useSpreadsheetStore((s) => {
    const sheet = s.sheets[s.activeSheetId];
    return JSON.stringify(sheet?.rowHeights ?? {});
  });
  const heights = JSON.parse(heightKey) as Record<string, number>;

  return (
    <>
      {Array.from({ length: rows }, (_, row) => (
        <RowHeaderCell key={row} row={row} height={heights[row] ?? DEFAULT_ROW_HEIGHT} />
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
