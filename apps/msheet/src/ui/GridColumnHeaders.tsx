import { memo, useMemo, type MouseEvent as ReactMouseEvent } from "react";
import { ColumnHeaderCell } from "./ColumnHeader";
import { ColumnHeaderCanvas } from "./HeaderCanvas";
import type { FreezePaneMetrics } from "./freeze-pane-layout";
import { getPaneAdjustedAxisPosition } from "./freeze-pane-layout";
import { HEADER_THIN_STROKE_WIDTH } from "./header-canvas-paint";
import { COL_HEADER_HEIGHT, ROW_HEADER_WIDTH } from "./layout/grid-constants";
import type { GridViewportState } from "./layout/grid-viewport-state";
import type { GridRenderTransaction } from "./spreadsheet-ui-renderer";
import type { GridLayoutMetrics, GridWindow } from "./spreadsheet-ui-layout";
import { getVisibleIndexes } from "./grid-visible-indexes";

type ColumnResizeStartHandler = (col: number, startClientX: number, startWidth: number) => void;
type ColumnSelectHandler = (col: number, shift: boolean, additive: boolean) => void;
type ColumnContextMenuHandler = (col: number, event: ReactMouseEvent<HTMLDivElement>) => void;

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
    () => [
      ...getVisibleIndexes(0, freeze.frozenColumns - 1),
      ...getVisibleIndexes(
        Math.max(visibleWindow.colStart, freeze.frozenColumns),
        visibleWindow.colEnd,
      ),
    ],
    [freeze.frozenColumns, visibleWindow.colEnd, visibleWindow.colStart],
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
      {columns.map((col) => {
        const left = layout.columnBoundaries[col] ?? 0;
        const right = layout.columnBoundaries[col + 1] ?? left;
        if (right <= left) return null;
        const isFrozenColumn = freeze.width > 0 && left < freeze.width;
        const headerCell = (
          <ColumnHeaderCell
            col={col}
            width={right - left}
            onResizeStart={onResizeStart}
            onResizeAutoFit={onResizeAutoFit}
            onSelect={onSelect}
            onContextMenu={onContextMenu}
            canvasOnly
          />
        );

        if (isFrozenColumn) {
          return (
            <div
              key={col}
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
            key={col}
            className="absolute top-0"
            style={{
              left: `${getPaneAdjustedAxisPosition(left, viewport.scrollLeft, freeze.width)}px`,
            }}
          >
            {headerCell}
          </div>
        );
      })}
    </div>
  );
});
