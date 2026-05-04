import { memo, useCallback } from "react";
import { COL_HEADER_HEIGHT } from "./layout/grid-constants";
import { getSpreadsheetColumnLabel } from "./spreadsheet-ui-session";

interface ColumnHeaderProps {
  col: number;
  width: number;
  onResizeStart: (col: number, startClientX: number, startWidth: number) => void;
  onResizeAutoFit: (col: number) => void;
  onSelect?: (col: number, shift: boolean, additive: boolean) => void;
  onContextMenu?: (col: number, event: React.MouseEvent<HTMLDivElement>) => void;
  canvasOnly?: boolean;
}

export const ColumnHeaderCell = memo(function ColumnHeaderCell({
  col,
  width,
  onResizeStart,
  onResizeAutoFit,
  onSelect,
  onContextMenu,
  canvasOnly = false,
}: ColumnHeaderProps) {
  const onHeaderMouseDown = useCallback(
    (e: React.MouseEvent) => {
      if (e.button !== 0 || !onSelect) return;
      e.preventDefault();
      onSelect(col, e.shiftKey, e.metaKey || e.ctrlKey);
    },
    [col, onSelect],
  );

  const onResizeMouseDown = useCallback(
    (e: React.MouseEvent) => {
      e.preventDefault();
      e.stopPropagation();
      onResizeStart(col, e.clientX, width);
    },
    [col, onResizeStart, width],
  );

  const onResizeDoubleClick = useCallback(
    (e: React.MouseEvent) => {
      e.preventDefault();
      e.stopPropagation();
      onResizeAutoFit(col);
    },
    [col, onResizeAutoFit],
  );

  return (
    <div
      className={
        canvasOnly
          ? "relative flex h-full items-center justify-center select-none text-transparent"
          : "relative flex items-center justify-center bg-gray-50 border-r border-b border-gray-300 text-[12px] font-medium text-gray-600 select-none"
      }
      style={{ width: `${width}px`, height: `${COL_HEADER_HEIGHT}px` }}
      data-testid={`column-header-cell-${col}`}
      onMouseDown={onHeaderMouseDown}
      onContextMenu={(event) => onContextMenu?.(col, event)}
    >
      {getSpreadsheetColumnLabel(col)}
      <div
        data-testid={`column-resize-handle-${col}`}
        className="pointer-events-auto absolute right-0 top-0 bottom-0 w-[4px] cursor-col-resize hover:bg-blue-400/25 z-10"
        onMouseDown={onResizeMouseDown}
        onDoubleClick={onResizeDoubleClick}
      />
    </div>
  );
});

export function ColumnHeaders({
  cols,
  getWidth,
  onResizeStart,
  onResizeAutoFit,
  onSelect,
  onContextMenu,
}: {
  cols: number;
  getWidth: (col: number) => number;
  onResizeStart: (col: number, startClientX: number, startWidth: number) => void;
  onResizeAutoFit: (col: number) => void;
  onSelect?: (col: number, shift: boolean, additive: boolean) => void;
  onContextMenu?: (col: number, event: React.MouseEvent<HTMLDivElement>) => void;
}) {
  return (
    <div className="flex">
      {Array.from({ length: cols }, (_, col) => (
        <ColumnHeaderCell
          key={col}
          col={col}
          width={getWidth(col)}
          onResizeStart={onResizeStart}
          onResizeAutoFit={onResizeAutoFit}
          onSelect={onSelect}
          onContextMenu={onContextMenu}
        />
      ))}
    </div>
  );
}
