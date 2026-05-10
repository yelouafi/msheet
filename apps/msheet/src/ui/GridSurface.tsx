import { memo, type MouseEvent as ReactMouseEvent, type PointerEvent as ReactPointerEvent } from "react";
import { CellEditor } from "./CellEditor";
import { FilterHeaderOverlay } from "./FilterHeaderOverlay";
import { GridContextMenuLayer } from "./GridContextMenuLayer";
import { TableTotalRowOverlay } from "./TableTotalRowOverlay";
import type { GridContextMenuState } from "./grid-context-menu-types";
import type { FreezePaneMetrics } from "./freeze-pane-layout";
import { COL_HEADER_HEIGHT, ROW_HEADER_WIDTH } from "./layout/grid-constants";
import type { GridRenderTransaction } from "./spreadsheet-ui-renderer";
import type { CellDisplayResolver } from "./spreadsheet-ui-session";
import type { GridLayoutMetrics, GridWindow } from "./spreadsheet-ui-layout";

interface GridSurfaceProps {
  bodyOverlayCursor: string | null;
  cols: number;
  contextMenu: GridContextMenuState | null;
  hiddenColumnsKey: string;
  hiddenRowsKey: string;
  freeze: FreezePaneMetrics;
  layout: GridLayoutMetrics;
  renderTransaction: GridRenderTransaction;
  resolveMeasuredDisplay: CellDisplayResolver;
  rows: number;
  tableSelectionCursor: string | null;
  visibleWindow: GridWindow;
  onCloseContextMenu: () => void;
  onContextMenu: (event: ReactMouseEvent<HTMLDivElement>) => void;
  onDoubleClick: (event: ReactMouseEvent<HTMLDivElement>) => void;
  onBodyOverlayPointerLeave: () => void;
  onBodyOverlayPointerMove: (event: ReactPointerEvent<HTMLDivElement>) => void;
  onPointerDown: (event: ReactPointerEvent<HTMLDivElement>) => void;
  onPointerLeave: () => void;
  onPointerMove: (event: ReactPointerEvent<HTMLDivElement>) => void;
}

export const GridSurface = memo(function GridSurface({
  bodyOverlayCursor,
  cols,
  contextMenu,
  hiddenColumnsKey,
  hiddenRowsKey,
  freeze,
  layout,
  renderTransaction,
  resolveMeasuredDisplay,
  rows,
  tableSelectionCursor,
  visibleWindow,
  onCloseContextMenu,
  onContextMenu,
  onDoubleClick,
  onBodyOverlayPointerLeave,
  onBodyOverlayPointerMove,
  onPointerDown,
  onPointerLeave,
  onPointerMove,
}: GridSurfaceProps) {
  return (
    <div
      data-testid="grid-surface"
      className="absolute z-[2] select-none"
      onPointerDown={onPointerDown}
      onPointerLeave={() => {
        onBodyOverlayPointerLeave();
        onPointerLeave();
      }}
      onPointerMove={(event) => {
        onBodyOverlayPointerMove(event);
        onPointerMove(event);
      }}
      onDoubleClick={onDoubleClick}
      onContextMenu={onContextMenu}
      style={{
        touchAction: "none",
        left: `${ROW_HEADER_WIDTH}px`,
        top: `${COL_HEADER_HEIGHT}px`,
        width: `${layout.width + freeze.width}px`,
        height: `${layout.height + freeze.height}px`,
        ...(bodyOverlayCursor ?? tableSelectionCursor
          ? { cursor: bodyOverlayCursor ?? tableSelectionCursor ?? undefined }
          : {}),
      }}
    >
      <FilterHeaderOverlay
        layout={layout}
        renderTransaction={renderTransaction}
        visibleWindow={visibleWindow}
        resolveDisplayText={(cell) => resolveMeasuredDisplay(cell).text}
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
