import { memo, type MouseEvent as ReactMouseEvent, type PointerEvent as ReactPointerEvent } from "react";
import { CellEditor } from "./CellEditor";
import { FillHandleOverlay } from "./FillHandleOverlay";
import { FilterHeaderOverlay } from "./FilterHeaderOverlay";
import { GridContextMenuLayer } from "./GridContextMenuLayer";
import { TableResizeOverlay } from "./TableResizeOverlay";
import { TableTotalRowOverlay } from "./TableTotalRowOverlay";
import type { GridContextMenuState } from "./grid-context-menu-types";
import type { TableResizePreview } from "./table-resize-overlay-model";
import type { FreezePaneMetrics } from "./freeze-pane-layout";
import type { GridRenderTransaction } from "./spreadsheet-ui-renderer";
import type {
  CellDisplayResolver,
  SpreadsheetTable,
} from "./spreadsheet-ui-session";
import type { GridLayoutMetrics, GridWindow } from "./spreadsheet-ui-layout";

interface GridSurfaceProps {
  cols: number;
  contextMenu: GridContextMenuState | null;
  hiddenColumnsKey: string;
  hiddenRowsKey: string;
  freeze: FreezePaneMetrics;
  layout: GridLayoutMetrics;
  renderTransaction: GridRenderTransaction;
  resolveMeasuredDisplay: CellDisplayResolver;
  rows: number;
  tableResizePreview: TableResizePreview | null;
  tableSelectionCursor: string | null;
  visibleWindow: GridWindow;
  onCloseContextMenu: () => void;
  onContextMenu: (event: ReactMouseEvent<HTMLDivElement>) => void;
  onDoubleClick: (event: ReactMouseEvent<HTMLDivElement>) => void;
  onFillHandleMouseDown: (event: ReactMouseEvent<HTMLDivElement>) => void;
  onPointerDown: (event: ReactPointerEvent<HTMLDivElement>) => void;
  onPointerLeave: () => void;
  onPointerMove: (event: ReactPointerEvent<HTMLDivElement>) => void;
  onTableResizeHandleMouseDown: (
    table: SpreadsheetTable,
    event: ReactMouseEvent<HTMLDivElement>,
  ) => void;
}

export const GridSurface = memo(function GridSurface({
  cols,
  contextMenu,
  hiddenColumnsKey,
  hiddenRowsKey,
  freeze,
  layout,
  renderTransaction,
  resolveMeasuredDisplay,
  rows,
  tableResizePreview,
  tableSelectionCursor,
  visibleWindow,
  onCloseContextMenu,
  onContextMenu,
  onDoubleClick,
  onFillHandleMouseDown,
  onPointerDown,
  onPointerLeave,
  onPointerMove,
  onTableResizeHandleMouseDown,
}: GridSurfaceProps) {
  return (
    <div
      data-testid="grid-surface"
      className="relative shrink-0 select-none"
      onPointerDown={onPointerDown}
      onPointerLeave={onPointerLeave}
      onPointerMove={onPointerMove}
      onDoubleClick={onDoubleClick}
      onContextMenu={onContextMenu}
      style={{
        touchAction: "none",
        width: `${layout.width + freeze.width}px`,
        height: `${layout.height + freeze.height}px`,
        ...(tableSelectionCursor ? { cursor: tableSelectionCursor } : {}),
      }}
    >
      <FilterHeaderOverlay
        layout={layout}
        renderTransaction={renderTransaction}
        visibleWindow={visibleWindow}
        resolveDisplayText={(cell) => resolveMeasuredDisplay(cell).text}
      />
      <FillHandleOverlay
        layout={layout}
        renderTransaction={renderTransaction}
        onHandleMouseDown={onFillHandleMouseDown}
      />
      <TableResizeOverlay
        layout={layout}
        preview={tableResizePreview}
        renderTransaction={renderTransaction}
        onHandleMouseDown={onTableResizeHandleMouseDown}
      />
      <TableTotalRowOverlay
        layout={layout}
        renderTransaction={renderTransaction}
      />
      <CellEditor layout={layout} renderTransaction={renderTransaction} />
      <GridContextMenuLayer
        cols={cols}
        contextMenu={contextMenu}
        hiddenColumnsKey={hiddenColumnsKey}
        hiddenRowsKey={hiddenRowsKey}
        onClose={onCloseContextMenu}
        rows={rows}
      />
    </div>
  );
});
