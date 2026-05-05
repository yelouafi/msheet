import { memo, useMemo, type MouseEvent as ReactMouseEvent } from "react";
import { ColumnHeaderCell } from "./ColumnHeader";
import { ColumnHeaderCanvas, CornerHeaderCanvas, RowHeaderCanvas } from "./HeaderCanvas";
import { RowHeaderCell } from "./RowHeader";
import { COL_HEADER_HEIGHT, ROW_HEADER_WIDTH } from "./layout/grid-constants";
import type { GridViewportState } from "./layout/grid-viewport-state";
import type { GridLayoutMetrics, GridWindow } from "./spreadsheet-ui-layout";

type ColumnResizeStartHandler = (col: number, startClientX: number, startWidth: number) => void;
type RowResizeStartHandler = (row: number, startClientY: number, startHeight: number) => void;
type ColumnSelectHandler = (col: number, shift: boolean, additive: boolean) => void;
type RowSelectHandler = (row: number, shift: boolean, additive: boolean) => void;
type ColumnContextMenuHandler = (col: number, event: ReactMouseEvent<HTMLDivElement>) => void;
type RowContextMenuHandler = (row: number, event: ReactMouseEvent<HTMLDivElement>) => void;

interface GridHeadersProps {
  layout: GridLayoutMetrics;
  viewport: GridViewportState;
  visibleWindow: GridWindow;
  onColumnResizeStart: ColumnResizeStartHandler;
  onColumnResizeAutoFit: (col: number) => void;
  onColumnSelect: ColumnSelectHandler;
  onColumnContextMenu: ColumnContextMenuHandler;
  onCornerMouseDown: (event: ReactMouseEvent<HTMLDivElement>) => void;
}

export const GridHeaders = memo(function GridHeaders({
  layout,
  viewport,
  visibleWindow,
  onColumnResizeStart,
  onColumnResizeAutoFit,
  onColumnSelect,
  onColumnContextMenu,
  onCornerMouseDown,
}: GridHeadersProps) {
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

interface GridRowHeadersProps {
  layout: GridLayoutMetrics;
  viewport: GridViewportState;
  visibleWindow: GridWindow;
  onRowResizeStart: RowResizeStartHandler;
  onRowResizeAutoFit: (row: number) => void;
  onRowSelect: RowSelectHandler;
  onRowContextMenu: RowContextMenuHandler;
}

export const GridRowHeaders = memo(function GridRowHeaders({
  layout,
  viewport,
  visibleWindow,
  onRowResizeStart,
  onRowResizeAutoFit,
  onRowSelect,
  onRowContextMenu,
}: GridRowHeadersProps) {
  return (
    <div
      className="sticky left-0 z-10 shrink-0"
      style={{
        width: `${ROW_HEADER_WIDTH}px`,
        height: `${layout.height}px`,
      }}
    >
      <RowHeaderColumn
        layout={layout}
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
    () => Array.from(
      { length: Math.max(0, visibleWindow.colEnd - visibleWindow.colStart + 1) },
      (_, index) => visibleWindow.colStart + index,
    ),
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

const RowHeaderColumn = memo(function RowHeaderColumn({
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
  onResizeStart: RowResizeStartHandler;
  onResizeAutoFit: (row: number) => void;
  onSelect: RowSelectHandler;
  onContextMenu: RowContextMenuHandler;
}) {
  const rows = useMemo(
    () => Array.from(
      { length: Math.max(0, visibleWindow.rowEnd - visibleWindow.rowStart + 1) },
      (_, index) => visibleWindow.rowStart + index,
    ),
    [visibleWindow.rowEnd, visibleWindow.rowStart],
  );

  return (
    <div className="relative" style={{ width: `${ROW_HEADER_WIDTH}px`, height: `${layout.height}px` }}>
      <RowHeaderCanvas layout={layout} viewport={viewport} visibleWindow={visibleWindow} />
      {rows.map((row) => {
        const top = layout.rowBoundaries[row] ?? 0;
        const bottom = layout.rowBoundaries[row + 1] ?? top;
        if (bottom <= top) return null;

        return (
          <div
            key={row}
            className="absolute left-0"
            style={{ top: `${top}px` }}
          >
            <RowHeaderCell
              row={row}
              height={bottom - top}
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
