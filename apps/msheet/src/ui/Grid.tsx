import { memo, useCallback, useEffect, useMemo, useRef, useState } from "react";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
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
import { createCellDisplayResolver } from "./spreadsheet-ui-session";
import type { GridLayoutMetrics, GridWindow } from "./spreadsheet-ui-layout";
import { useDocumentFontVersion } from "./use-document-font-version";
import { useGridContextMenuModel } from "./use-grid-context-menu-model";
import { useGridContextMenuCommands } from "./use-grid-context-menu-commands";
import { useGridKeyboardClipboardHandlers } from "./use-grid-keyboard-clipboard-handlers";
import { useGridResize } from "./use-grid-resize";
import { useGridAutofillDrag } from "./use-grid-autofill-drag";
import { useGridPointerDrag } from "./use-grid-pointer-drag";
import { useGridHeaderInteractions } from "./use-grid-header-interactions";
import { useGridBodyInteractions } from "./use-grid-body-interactions";

interface GridContextMenuState {
  x: number;
  y: number;
  kind: GridContextMenuKind;
}

export function Grid() {
  const rows = useSpreadsheetStore((s) => s.config.rows);
  const cols = useSpreadsheetStore((s) => s.config.cols);
  const gridRef = useRef<HTMLDivElement>(null);
  const layout = useActiveSheetLayoutMetrics();
  const fontVersion = useDocumentFontVersion();
  const [contextMenu, setContextMenu] = useState<GridContextMenuState | null>(null);
  const activeSheetId = useSpreadsheetStore((s) => s.activeSheetId);
  const locale = useSpreadsheetStore((s) => s.locale);
  const functionLanguage = useSpreadsheetStore((s) => s.functionLanguage);
  const dateOrderPreference = useSpreadsheetStore((s) => s.dateOrderPreference);
  const decimalSeparator = useSpreadsheetStore((s) => s.decimalSeparator);
  const thousandsSeparator = useSpreadsheetStore((s) => s.thousandsSeparator);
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
  const openContextMenu = useCallback((nextContextMenu: GridContextMenuState) => {
    setContextMenu(nextContextMenu);
  }, []);
  const contextMenuModel = useGridContextMenuModel({
    cols,
    hiddenColumnsKey: activeSheetHiddenColumnsKey,
    hiddenRowsKey: activeSheetHiddenRowsKey,
    rows,
  });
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

  const {
    fillPreview,
    onFillHandleMouseDown: handleFillHandleMouseDown,
  } = useGridAutofillDrag({
    gridRef,
    getCellFromPoint,
  });
  const {
    onPointerDown: handlePointerDown,
  } = useGridPointerDrag({
    gridRef,
    getCellFromPoint,
    onCloseContextMenu: closeContextMenu,
  });
  const {
    onColumnHeaderSelect: handleColumnHeaderSelect,
    onRowHeaderSelect: handleRowHeaderSelect,
    onColumnHeaderContextMenu: handleColumnHeaderContextMenu,
    onRowHeaderContextMenu: handleRowHeaderContextMenu,
    onCornerHeaderMouseDown: handleCornerHeaderMouseDown,
  } = useGridHeaderInteractions({
    gridRef,
    layout,
    rows,
    cols,
    onOpenContextMenu: openContextMenu,
  });
  const {
    onDoubleClick: handleDoubleClick,
    onContextMenu: handleContextMenu,
  } = useGridBodyInteractions({
    gridRef,
    rows,
    cols,
    getCellFromPoint,
    onCloseContextMenu: closeContextMenu,
    onOpenContextMenu: openContextMenu,
  });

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
              onClose={closeContextMenu}
              {...contextMenuModel}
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
