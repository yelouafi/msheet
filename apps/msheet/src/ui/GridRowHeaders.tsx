import { memo, useMemo, type MouseEvent as ReactMouseEvent } from "react";
import { RowHeaderCanvas } from "./HeaderCanvas";
import { RowHeaderCell } from "./RowHeader";
import type { FreezePaneMetrics } from "./freeze-pane-layout";
import { getPaneAdjustedAxisPosition } from "./freeze-pane-layout";
import { HEADER_THIN_STROKE_WIDTH } from "./header-canvas-paint";
import { COL_HEADER_HEIGHT, ROW_HEADER_WIDTH } from "./layout/grid-constants";
import type { GridViewportState } from "./layout/grid-viewport-state";
import type { GridRenderTransaction } from "./spreadsheet-ui-renderer";
import type { GridLayoutMetrics, GridWindow } from "./spreadsheet-ui-layout";
import { getVisibleIndexes } from "./grid-visible-indexes";

type RowResizeStartHandler = (row: number, startClientY: number, startHeight: number) => void;
type RowSelectHandler = (row: number, shift: boolean, additive: boolean) => void;
type RowContextMenuHandler = (row: number, event: ReactMouseEvent<HTMLDivElement>) => void;

interface GridRowHeadersProps {
  freeze: FreezePaneMetrics;
  layout: GridLayoutMetrics;
  renderTransaction: GridRenderTransaction;
  viewport: GridViewportState;
  visibleWindow: GridWindow;
  onRowResizeStart: RowResizeStartHandler;
  onRowResizeAutoFit: (row: number) => void;
  onRowSelect: RowSelectHandler;
  onRowContextMenu: RowContextMenuHandler;
}

export const GridRowHeaders = memo(function GridRowHeaders({
  freeze,
  layout,
  renderTransaction,
  viewport,
  visibleWindow,
  onRowResizeStart,
  onRowResizeAutoFit,
  onRowSelect,
  onRowContextMenu,
}: GridRowHeadersProps) {
  return (
    <div
      className="sticky left-0 z-30 shrink-0"
      style={{
        width: `${ROW_HEADER_WIDTH}px`,
        height: `${layout.height + freeze.height}px`,
      }}
    >
      <RowHeaderColumn
        freeze={freeze}
        layout={layout}
        renderTransaction={renderTransaction}
        viewport={viewport}
        visibleWindow={visibleWindow}
        onResizeStart={onRowResizeStart}
        onResizeAutoFit={onRowResizeAutoFit}
        onSelect={onRowSelect}
        onContextMenu={onRowContextMenu}
      />
    </div>
  );
});

const RowHeaderColumn = memo(function RowHeaderColumn({
  freeze,
  layout,
  renderTransaction,
  viewport,
  visibleWindow,
  onResizeStart,
  onResizeAutoFit,
  onSelect,
  onContextMenu,
}: {
  freeze: FreezePaneMetrics;
  layout: GridLayoutMetrics;
  renderTransaction: GridRenderTransaction;
  viewport: GridViewportState;
  visibleWindow: GridWindow;
  onResizeStart: RowResizeStartHandler;
  onResizeAutoFit: (row: number) => void;
  onSelect: RowSelectHandler;
  onContextMenu: RowContextMenuHandler;
}) {
  const rows = useMemo(
    () => [
      ...getVisibleIndexes(0, freeze.frozenRows - 1),
      ...getVisibleIndexes(
        Math.max(visibleWindow.rowStart, freeze.frozenRows),
        visibleWindow.rowEnd,
      ),
    ],
    [freeze.frozenRows, visibleWindow.rowEnd, visibleWindow.rowStart],
  );

  return (
    <div
      data-testid="row-header-column"
      className="relative"
      style={{
        clipPath: viewport.scrollTop > 0
          ? `inset(${viewport.scrollTop}px -${HEADER_THIN_STROKE_WIDTH}px 0 0)`
          : undefined,
        width: `${ROW_HEADER_WIDTH}px`,
        height: `${layout.height + freeze.height}px`,
      }}
    >
      <RowHeaderCanvas
        layout={layout}
        renderTransaction={renderTransaction}
        viewport={viewport}
        visibleWindow={visibleWindow}
      />
      {rows.map((row) => {
        const top = layout.rowBoundaries[row] ?? 0;
        const bottom = layout.rowBoundaries[row + 1] ?? top;
        if (bottom <= top) return null;
        const isFrozenRow = freeze.height > 0 && top < freeze.height;
        const rowHeaderCell = (
          <RowHeaderCell
            row={row}
            height={bottom - top}
            onResizeStart={onResizeStart}
            onResizeAutoFit={onResizeAutoFit}
            onSelect={onSelect}
            onContextMenu={onContextMenu}
            canvasOnly
          />
        );

        if (isFrozenRow) {
          return (
            <div
              key={row}
              className="sticky"
              style={{
                top: `${COL_HEADER_HEIGHT}px`,
                width: 0,
                height: 0,
                zIndex: 2,
              }}
            >
              <div
                className="absolute left-0"
                style={{ top: `${top}px` }}
              >
                {rowHeaderCell}
              </div>
            </div>
          );
        }

        return (
          <div
            key={row}
            className="absolute left-0"
            style={{
              top: `${getPaneAdjustedAxisPosition(top, viewport.scrollTop, freeze.height)}px`,
            }}
          >
            {rowHeaderCell}
          </div>
        );
      })}
    </div>
  );
});
