import { memo, useMemo, type MouseEvent as ReactMouseEvent } from "react";
import { ColumnHeaderCell } from "./ColumnHeader";
import { ColumnHeaderCanvas } from "./HeaderCanvas";
import type { FreezePaneMetrics } from "./freeze-pane-layout";
import { HEADER_THIN_STROKE_WIDTH } from "./header-canvas-paint";
import { COL_HEADER_HEIGHT, ROW_HEADER_WIDTH } from "./layout/grid-constants";
import type { GridViewportState } from "./layout/grid-viewport-state";
import type { GridRenderTransaction } from "./spreadsheet-ui-renderer";
import type { GridLayoutMetrics, GridWindow } from "./spreadsheet-ui-layout";
import { getVisibleIndexes } from "./grid-visible-indexes";

type ColumnResizeStartHandler = (col: number, startClientX: number, startWidth: number) => void;
type ColumnSelectHandler = (col: number, shift: boolean, additive: boolean) => void;
type ColumnContextMenuHandler = (col: number, event: ReactMouseEvent<HTMLDivElement>) => void;

interface ColumnHeaderHitbox {
  col: number;
  frozen: boolean;
  left: number;
  width: number;
}

interface GridColumnHeadersProps {
  freeze: FreezePaneMetrics;
  layout: GridLayoutMetrics;
  renderTransaction: GridRenderTransaction;
  viewport: GridViewportState;
  visibleWindow: GridWindow;
  onColumnResizeStart: ColumnResizeStartHandler;
  onColumnResizeAutoFit: (col: number) => void;
  onColumnSelect: ColumnSelectHandler;
  onColumnContextMenu: ColumnContextMenuHandler;
}

export const GridColumnHeaders = memo(function GridColumnHeaders({
  freeze,
  layout,
  renderTransaction,
  viewport,
  visibleWindow,
  onColumnResizeStart,
  onColumnResizeAutoFit,
  onColumnSelect,
  onColumnContextMenu,
}: GridColumnHeadersProps) {
  return (
    <>
      <div
        className="sticky top-0 z-40"
        style={{
          marginLeft: `${ROW_HEADER_WIDTH}px`,
          width: `${layout.width + freeze.width}px`,
          height: `${COL_HEADER_HEIGHT}px`,
        }}
      >
        <ColumnHeaderRow
          freeze={freeze}
          layout={layout}
          renderTransaction={renderTransaction}
          viewport={viewport}
          visibleWindow={visibleWindow}
          onResizeStart={onColumnResizeStart}
          onResizeAutoFit={onColumnResizeAutoFit}
          onSelect={onColumnSelect}
          onContextMenu={onColumnContextMenu}
        />
      </div>
    </>
  );
});

const ColumnHeaderRow = memo(function ColumnHeaderRow({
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
  onResizeStart: ColumnResizeStartHandler;
  onResizeAutoFit: (col: number) => void;
  onSelect: ColumnSelectHandler;
  onContextMenu: ColumnContextMenuHandler;
}) {
  const columns = useMemo(
    () => getColumnHeaderHitboxes(layout, renderTransaction),
    [layout, renderTransaction],
  );

  return (
    <div
      data-testid="column-header-row"
      className="relative h-full"
      style={{
        clipPath: viewport.scrollLeft > 0
          ? `inset(0 0 -${HEADER_THIN_STROKE_WIDTH}px ${viewport.scrollLeft}px)`
          : undefined,
        width: `${layout.width + freeze.width}px`,
      }}
    >
      <ColumnHeaderCanvas
        layout={layout}
        renderTransaction={renderTransaction}
        viewport={viewport}
        visibleWindow={visibleWindow}
      />
      {columns.map(({ col, frozen, left, width }) => {
        const headerCell = (
          <ColumnHeaderCell
            col={col}
            width={width}
            onResizeStart={onResizeStart}
            onResizeAutoFit={onResizeAutoFit}
            onSelect={onSelect}
            onContextMenu={onContextMenu}
            canvasOnly
          />
        );

        if (frozen) {
          return (
            <div
              key={`frozen:${col}`}
              className="sticky"
              style={{
                left: `${ROW_HEADER_WIDTH}px`,
                width: 0,
                height: 0,
                zIndex: 2,
              }}
            >
              <div
                className="absolute top-0"
                style={{ left: `${left}px` }}
              >
                {headerCell}
              </div>
            </div>
          );
        }

        return (
          <div
            key={`body:${col}`}
            className="absolute top-0"
            style={{
              left: `${left}px`,
            }}
          >
            {headerCell}
          </div>
        );
      })}
    </div>
  );
});

function getColumnHeaderHitboxes(
  layout: GridLayoutMetrics,
  renderTransaction: GridRenderTransaction,
): ColumnHeaderHitbox[] {
  return renderTransaction.columnHeaderPanes.flatMap((pane) =>
    getVisibleIndexes(pane.window.start, pane.window.end).flatMap((col) => {
      const left = layout.columnBoundaries[col] ?? 0;
      const right = layout.columnBoundaries[col + 1] ?? left;
      if (right <= left) return [];

      return [{
        col,
        frozen: pane.frozen,
        left,
        width: right - left,
      }];
    })
  );
}
