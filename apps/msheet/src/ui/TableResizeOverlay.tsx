import { memo, type MouseEvent as ReactMouseEvent } from "react";
import { createBoundsCornerHandleModel } from "@msheet/renderer";
import type { GridLayoutMetrics } from "./spreadsheet-ui-layout";
import type { GridRenderTransaction } from "./spreadsheet-ui-renderer";
import type { SpreadsheetTable } from "./spreadsheet-ui-session";
import { GridStickyPane, getStickyPanePositionStyle } from "./GridStickyPane";
import {
  findActiveTable,
  getTableBounds,
  getTableResizeFrameBounds,
  TABLE_RESIZE_HANDLE_SIZE,
  type TableResizePreview,
} from "./table-resize-overlay-model";
import { useTableResizeOverlayStoreBridge } from "./use-table-resize-overlay-store-bridge";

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
  const handleModel = createBoundsCornerHandleModel({
    bounds: frameBounds,
    layout,
    renderTransaction,
    size: TABLE_RESIZE_HANDLE_SIZE,
  });
  if (!handleModel) return null;

  const stickyX = handleModel.stickyX === true;
  const stickyY = handleModel.stickyY === true;
  const placement = {
    stickyLeftOffset: handleModel.stickyLeftOffset,
    stickyTopOffset: handleModel.stickyTopOffset,
    stickyX,
    stickyY,
  };
  const handle = (
    <div
      data-testid="table-resize-handle"
      className="absolute z-[18]"
      style={{
        ...getStickyPanePositionStyle({
          left: handleModel.rect.left,
          placement,
          top: handleModel.rect.top,
        }),
        width: `${handleModel.rect.width}px`,
        height: `${handleModel.rect.height}px`,
        cursor: "nwse-resize",
        opacity: 0,
      }}
      onPointerDownCapture={(event) => {
        event.stopPropagation();
      }}
      onMouseDown={(event) => onHandleMouseDown(activeTable, event)}
      title="Resize table"
    />
  );

  return (
    <GridStickyPane
      stickyX={stickyX}
      stickyY={stickyY}
      zIndex={18}
    >
      {handle}
    </GridStickyPane>
  );
});
