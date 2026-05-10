import { memo, type MouseEvent as ReactMouseEvent } from "react";
import type {
  GridLayoutMetrics,
  LayoutRect,
} from "./spreadsheet-ui-layout";
import {
  getSheetOverlayRenderGeometry,
  type GridRenderTransaction,
} from "./spreadsheet-ui-renderer";
import type { SpreadsheetTable } from "./spreadsheet-ui-session";
import {
  findActiveTable,
  getTableBounds,
  getTableResizeFrameBounds,
  getTableResizeLayoutRect,
  type TableResizePreview,
} from "./table-resize-overlay-model";
import { useTableResizeOverlayStoreBridge } from "./use-table-resize-overlay-store-bridge";

const TABLE_RESIZE_HANDLE_SIZE = 9;

interface TableResizeOverlayProps {
  layout: GridLayoutMetrics;
  preview: TableResizePreview | null;
  renderTransaction: GridRenderTransaction;
  onHandleMouseDown: (
    table: SpreadsheetTable,
    event: ReactMouseEvent<HTMLDivElement>,
  ) => void;
}

export const TableResizeOverlay = memo(function TableResizeOverlay({
  layout,
  preview,
  renderTransaction,
  onHandleMouseDown,
}: TableResizeOverlayProps) {
  const {
    activeCell,
    activeSheetId,
    editingCell,
    tables,
  } = useTableResizeOverlayStoreBridge();

  if (editingCell) return null;

  const activeTable = findActiveTable(tables, activeSheetId, activeCell);
  if (!activeTable) return null;

  const activeBounds = getTableBounds(activeTable);
  const handleBounds = preview?.tableId === activeTable.id ? preview.bounds : activeBounds;
  const frameBounds = getTableResizeFrameBounds(activeTable, handleBounds);
  const handleRect = getTableResizeLayoutRect(layout, frameBounds);
  if (!handleRect || handleRect.width <= 0 || handleRect.height <= 0) return null;
  const adjustedHandleRect = getSheetOverlayRenderGeometry(renderTransaction, handleRect)?.rect;
  if (!adjustedHandleRect) return null;

  return (
    <>
      {preview?.tableId === activeTable.id ? (
        <TableResizePreviewFrame rect={adjustedHandleRect} />
      ) : null}
      <div
        data-testid="table-resize-handle"
        className="absolute z-[18] rounded-[1px] border border-white bg-[#107c41] shadow-sm"
        style={{
          left: `${adjustedHandleRect.left + adjustedHandleRect.width - (TABLE_RESIZE_HANDLE_SIZE / 2)}px`,
          top: `${adjustedHandleRect.top + adjustedHandleRect.height - (TABLE_RESIZE_HANDLE_SIZE / 2)}px`,
          width: `${TABLE_RESIZE_HANDLE_SIZE}px`,
          height: `${TABLE_RESIZE_HANDLE_SIZE}px`,
          cursor: "nwse-resize",
        }}
        onPointerDownCapture={(event) => {
          event.stopPropagation();
        }}
        onMouseDown={(event) => onHandleMouseDown(activeTable, event)}
        title="Resize table"
      />
    </>
  );
});

function TableResizePreviewFrame({ rect }: { rect: LayoutRect }) {
  return (
    <div
      data-testid="table-resize-preview"
      className="pointer-events-none absolute z-[17] border-2 border-dashed border-[#107c41]"
      style={{
        left: `${rect.left}px`,
        top: `${rect.top}px`,
        width: `${rect.width}px`,
        height: `${rect.height}px`,
      }}
    />
  );
}
