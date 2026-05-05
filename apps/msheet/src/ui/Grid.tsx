import { useCallback, useEffect, useRef } from "react";
import { BorderOverlay } from "./BorderOverlay";
import { CellEditor } from "./CellEditor";
import { ClipboardOverlay } from "./ClipboardOverlay";
import { FillHandleOverlay } from "./FillHandleOverlay";
import { FilterHeaderOverlay } from "./FilterHeaderOverlay";
import { RefHighlightOverlay } from "./RefHighlightOverlay";
import { GridContextMenuLayer } from "./GridContextMenuLayer";
import { GridHeaders, GridRowHeaders } from "./GridHeaders";
import { GridResizeOverlay } from "./GridResizeOverlay";
import { SheetCanvas } from "./SheetCanvas";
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
          <GridContextMenuLayer
            cols={cols}
            contextMenu={contextMenu}
            hiddenColumnsKey={activeSheetHiddenColumnsKey}
            hiddenRowsKey={activeSheetHiddenRowsKey}
            onClose={closeContextMenu}
            rows={rows}
          />
        </div>
      </div>
      <GridResizeOverlay gridRef={gridRef} resizePreview={resizePreview} />
    </div>
  );
}
