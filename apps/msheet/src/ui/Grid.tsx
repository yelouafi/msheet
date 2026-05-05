import { useCallback, useEffect, useRef } from "react";
import { GridHeaders, GridRowHeaders } from "./GridHeaders";
import { GridResizeOverlay } from "./GridResizeOverlay";
import { GridSurface } from "./GridSurface";
import { getCellFromClientPoint, useActiveSheetLayoutMetrics } from "./layout/sheet-layout";
import { useGridWindow } from "./layout/use-grid-window";
import { useDocumentFontVersion } from "./use-document-font-version";
import { useGridContextMenuController } from "./use-grid-context-menu-controller";
import { useGridKeyboardClipboardHandlers } from "./use-grid-keyboard-clipboard-handlers";
import { useGridResize } from "./use-grid-resize";
import { useGridAutofillDrag } from "./use-grid-autofill-drag";
import { useGridPointerDrag } from "./use-grid-pointer-drag";
import { useGridHeaderInteractions } from "./use-grid-header-interactions";
import { useGridBodyInteractions } from "./use-grid-body-interactions";
import { useGridStoreBridge } from "./use-grid-store-bridge";

export function Grid() {
  const {
    activeSheetCellsKey,
    activeSheetColumnWidthsKey,
    activeSheetHiddenColumnsKey,
    activeSheetHiddenRowsKey,
    activeSheetId,
    activeSheetMergesKey,
    cols,
    editingCell,
    resolveMeasuredDisplay,
    rows,
  } = useGridStoreBridge();
  const gridRef = useRef<HTMLDivElement>(null);
  const layout = useActiveSheetLayoutMetrics();
  const fontVersion = useDocumentFontVersion();
  const {
    closeContextMenu,
    contextMenu,
    openContextMenu,
  } = useGridContextMenuController();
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
  useEffect(() => {
    if (editingCell) return;
    gridRef.current?.focus();
  }, [editingCell]);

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
      <GridHeaders
        layout={layout}
        viewport={viewport}
        visibleWindow={visibleWindow}
        onColumnResizeStart={handleColumnResizeStart}
        onColumnResizeAutoFit={handleColumnResizeAutoFit}
        onColumnSelect={handleColumnHeaderSelect}
        onColumnContextMenu={handleColumnHeaderContextMenu}
        onCornerMouseDown={handleCornerHeaderMouseDown}
      />

      {/* Body: row headers + cells */}
      <div className="flex">
        <GridRowHeaders
          layout={layout}
          viewport={viewport}
          visibleWindow={visibleWindow}
          onRowResizeStart={handleRowResizeStart}
          onRowResizeAutoFit={handleRowResizeAutoFit}
          onRowSelect={handleRowHeaderSelect}
          onRowContextMenu={handleRowHeaderContextMenu}
        />
        <GridSurface
          cols={cols}
          contextMenu={contextMenu}
          fillPreview={fillPreview}
          fontVersion={fontVersion}
          hiddenColumnsKey={activeSheetHiddenColumnsKey}
          hiddenRowsKey={activeSheetHiddenRowsKey}
          layout={layout}
          resolveMeasuredDisplay={resolveMeasuredDisplay}
          rows={rows}
          viewport={viewport}
          visibleWindow={visibleWindow}
          onCloseContextMenu={closeContextMenu}
          onContextMenu={handleContextMenu}
          onDoubleClick={handleDoubleClick}
          onFillHandleMouseDown={handleFillHandleMouseDown}
          onPointerDown={handlePointerDown}
        />
      </div>
      <GridResizeOverlay gridRef={gridRef} resizePreview={resizePreview} />
    </div>
  );
}
