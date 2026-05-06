import { memo, useMemo, type MouseEvent as ReactMouseEvent } from "react";
import { ColumnHeaderCell } from "./ColumnHeader";
import { ColumnHeaderCanvas, CornerHeaderCanvas } from "./HeaderCanvas";
import { COL_HEADER_HEIGHT, ROW_HEADER_WIDTH } from "./layout/grid-constants";
import type { GridViewportState } from "./layout/grid-viewport-state";
import type { GridLayoutMetrics, GridWindow } from "./spreadsheet-ui-layout";
import { getVisibleIndexes } from "./grid-visible-indexes";

type ColumnResizeStartHandler = (col: number, startClientX: number, startWidth: number) => void;
type ColumnSelectHandler = (col: number, shift: boolean, additive: boolean) => void;
type ColumnContextMenuHandler = (col: number, event: ReactMouseEvent<HTMLDivElement>) => void;

interface GridColumnHeadersProps {
  layout: GridLayoutMetrics;
  viewport: GridViewportState;
  visibleWindow: GridWindow;
  onColumnResizeStart: ColumnResizeStartHandler;
  onColumnResizeAutoFit: (col: number) => void;
  onColumnSelect: ColumnSelectHandler;
  onColumnContextMenu: ColumnContextMenuHandler;
  onCornerMouseDown: (event: ReactMouseEvent<HTMLDivElement>) => void;
}

export const GridColumnHeaders = memo(function GridColumnHeaders({
  layout,
  viewport,
  visibleWindow,
  onColumnResizeStart,
  onColumnResizeAutoFit,
  onColumnSelect,
  onColumnContextMenu,
  onCornerMouseDown,
}: GridColumnHeadersProps) {
  return (
    <>
      <CornerHeaderCanvas />
      <div
        data-testid="corner-header-hitbox"
        aria-label="Select all cells"
        className="absolute top-0 left-0 z-40 cursor-pointer"
        style={{
          width: `${ROW_HEADER_WIDTH}px`,
          height: `${COL_HEADER_HEIGHT}px`,
        }}
        onMouseDown={onCornerMouseDown}
      />

      <div
        className="sticky top-0 z-20"
        style={{
          marginLeft: `${ROW_HEADER_WIDTH}px`,
          width: `${layout.width}px`,
          height: `${COL_HEADER_HEIGHT}px`,
        }}
      >
        <ColumnHeaderRow
          layout={layout}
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
  layout,
  viewport,
  visibleWindow,
  onResizeStart,
  onResizeAutoFit,
  onSelect,
  onContextMenu,
}: {
  layout: GridLayoutMetrics;
  viewport: GridViewportState;
  visibleWindow: GridWindow;
  onResizeStart: ColumnResizeStartHandler;
  onResizeAutoFit: (col: number) => void;
  onSelect: ColumnSelectHandler;
  onContextMenu: ColumnContextMenuHandler;
}) {
  const columns = useMemo(
    () => getVisibleIndexes(visibleWindow.colStart, visibleWindow.colEnd),
    [visibleWindow.colEnd, visibleWindow.colStart],
  );

  return (
    <div className="relative h-full" style={{ width: `${layout.width}px` }}>
      <ColumnHeaderCanvas layout={layout} viewport={viewport} visibleWindow={visibleWindow} />
      {columns.map((col) => {
        const left = layout.columnBoundaries[col] ?? 0;
        const right = layout.columnBoundaries[col + 1] ?? left;
        if (right <= left) return null;

        return (
          <div
            key={col}
            className="absolute top-0"
            style={{ left: `${left}px` }}
          >
            <ColumnHeaderCell
              col={col}
              width={right - left}
              onResizeStart={onResizeStart}
              onResizeAutoFit={onResizeAutoFit}
              onSelect={onSelect}
              onContextMenu={onContextMenu}
              canvasOnly
            />
          </div>
        );
      })}
    </div>
  );
});
