import { memo, type MouseEvent as ReactMouseEvent, type PointerEvent as ReactPointerEvent } from "react";
import { BorderOverlay } from "./BorderOverlay";
import { CellEditor } from "./CellEditor";
import { ClipboardOverlay } from "./ClipboardOverlay";
import { FillHandleOverlay } from "./FillHandleOverlay";
import { FilterHeaderOverlay } from "./FilterHeaderOverlay";
import { GridContextMenuLayer } from "./GridContextMenuLayer";
import { RefHighlightOverlay } from "./RefHighlightOverlay";
import { SheetCanvas } from "./SheetCanvas";
import { TableResizeOverlay } from "./TableResizeOverlay";
import { TableTotalRowOverlay } from "./TableTotalRowOverlay";
import type { GridContextMenuState } from "./grid-context-menu-types";
import type { GridViewportState } from "./layout/grid-viewport-state";
import type { TableResizePreview } from "./table-resize-overlay-model";
import type {
  AutofillPlan,
  CellDisplayResolver,
  SpreadsheetTable,
} from "./spreadsheet-ui-session";
import type { GridLayoutMetrics, GridWindow } from "./spreadsheet-ui-layout";

interface GridSurfaceProps {
  cols: number;
  contextMenu: GridContextMenuState | null;
  fillPreview: AutofillPlan | null;
  fontVersion: number;
  hiddenColumnsKey: string;
  hiddenRowsKey: string;
  layout: GridLayoutMetrics;
  resolveMeasuredDisplay: CellDisplayResolver;
  rows: number;
  tableResizePreview: TableResizePreview | null;
  tableSelectionCursor: string | null;
  viewport: GridViewportState;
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
  fillPreview,
  fontVersion,
  hiddenColumnsKey,
  hiddenRowsKey,
  layout,
  resolveMeasuredDisplay,
  rows,
  tableResizePreview,
  tableSelectionCursor,
  viewport,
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
        width: `${layout.width}px`,
        height: `${layout.height}px`,
        ...(tableSelectionCursor ? { cursor: tableSelectionCursor } : {}),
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
        onHandleMouseDown={onFillHandleMouseDown}
      />
      <TableResizeOverlay
        layout={layout}
        preview={tableResizePreview}
        onHandleMouseDown={onTableResizeHandleMouseDown}
      />
      <TableTotalRowOverlay
        layout={layout}
        viewport={viewport}
      />
      <ClipboardOverlay layout={layout} />
      <RefHighlightOverlay layout={layout} />
      <CellEditor layout={layout} />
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
