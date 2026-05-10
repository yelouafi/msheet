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
import { COL_HEADER_HEIGHT, ROW_HEADER_WIDTH } from "./layout/grid-constants";
import type { GridViewportState } from "./layout/grid-viewport-state";
import type { TableResizePreview } from "./table-resize-overlay-model";
import type { FreezePaneMetrics } from "./freeze-pane-layout";
import type { GridRenderTransaction } from "./spreadsheet-ui-renderer";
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
  freeze: FreezePaneMetrics;
  layout: GridLayoutMetrics;
  renderTransaction: GridRenderTransaction;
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
  freeze,
  layout,
  renderTransaction,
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
        width: `${layout.width + freeze.width}px`,
        height: `${layout.height + freeze.height}px`,
        ...(tableSelectionCursor ? { cursor: tableSelectionCursor } : {}),
      }}
    >
      <SheetCanvas
        layout={layout}
        freeze={freeze}
        renderTransaction={renderTransaction}
        viewport={viewport}
        fontVersion={fontVersion}
      />
      <FreezePaneDivider renderTransaction={renderTransaction} />
      <FilterHeaderOverlay
        layout={layout}
        freeze={freeze}
        viewport={viewport}
        visibleWindow={visibleWindow}
        resolveDisplayText={(cell) => resolveMeasuredDisplay(cell).text}
      />
      <BorderOverlay layout={layout} renderTransaction={renderTransaction} />
      <FillHandleOverlay
        layout={layout}
        freeze={freeze}
        preview={fillPreview}
        renderTransaction={renderTransaction}
        viewport={viewport}
        onHandleMouseDown={onFillHandleMouseDown}
      />
      <TableResizeOverlay
        layout={layout}
        freeze={freeze}
        preview={tableResizePreview}
        viewport={viewport}
        onHandleMouseDown={onTableResizeHandleMouseDown}
      />
      <TableTotalRowOverlay
        layout={layout}
        freeze={freeze}
        viewport={viewport}
      />
      <ClipboardOverlay layout={layout} freeze={freeze} viewport={viewport} />
      <RefHighlightOverlay layout={layout} freeze={freeze} viewport={viewport} />
      <CellEditor layout={layout} freeze={freeze} viewport={viewport} />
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

function FreezePaneDivider({
  renderTransaction,
}: {
  renderTransaction: GridRenderTransaction;
}) {
  const dividers = [];
  const { freeze, sheetSurfaceRect } = renderTransaction;

  if (freeze.width > 0) {
    dividers.push(
      <div
        key="vertical"
        className="sticky pointer-events-none"
        style={{
          left: `${ROW_HEADER_WIDTH}px`,
          top: `${COL_HEADER_HEIGHT}px`,
          width: 0,
          height: 0,
          zIndex: 4,
        }}
      >
        <div
          data-testid="freeze-pane-vertical-divider"
          className="absolute top-0 pointer-events-none bg-slate-400/70"
          style={{
            left: `${freeze.width - 1}px`,
            width: "1px",
            height: `${sheetSurfaceRect.height}px`,
          }}
        />
      </div>,
    );
  }

  if (freeze.height > 0) {
    dividers.push(
      <div
        key="horizontal"
        className="sticky pointer-events-none"
        style={{
          left: `${ROW_HEADER_WIDTH}px`,
          top: `${COL_HEADER_HEIGHT}px`,
          width: 0,
          height: 0,
          zIndex: 4,
        }}
      >
        <div
          data-testid="freeze-pane-horizontal-divider"
          className="absolute left-0 pointer-events-none bg-slate-400/70"
          style={{
            top: `${freeze.height - 1}px`,
            width: `${sheetSurfaceRect.width}px`,
            height: "1px",
          }}
        />
      </div>,
    );
  }

  return dividers.length > 0 ? <>{dividers}</> : null;
}
