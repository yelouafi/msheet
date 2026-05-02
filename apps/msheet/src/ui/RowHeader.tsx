import { memo, useCallback } from "react";
import { ROW_HEADER_WIDTH } from "./layout/grid-constants";

interface RowHeaderProps {
  row: number;
  height: number;
  onResizeStart: (row: number, startClientY: number, startHeight: number) => void;
  onResizeAutoFit: (row: number) => void;
  onSelect?: (row: number, shift: boolean, additive: boolean) => void;
  onContextMenu?: (row: number, event: React.MouseEvent<HTMLDivElement>) => void;
  canvasOnly?: boolean;
}

export const RowHeaderCell = memo(function RowHeaderCell({
  row,
  height,
  onResizeStart,
  onResizeAutoFit,
  onSelect,
  onContextMenu,
  canvasOnly = false,
}: RowHeaderProps) {
  const onHeaderMouseDown = useCallback(
    (e: React.MouseEvent) => {
      if (e.button !== 0 || !onSelect) return;
      e.preventDefault();
      onSelect(row, e.shiftKey, e.metaKey || e.ctrlKey);
    },
    [onSelect, row],
  );

  const onResizeMouseDown = useCallback(
    (e: React.MouseEvent) => {
      e.preventDefault();
      e.stopPropagation();
      onResizeStart(row, e.clientY, height);
    },
    [height, onResizeStart, row],
  );

  const onResizeDoubleClick = useCallback(
    (e: React.MouseEvent) => {
      e.preventDefault();
      e.stopPropagation();
      onResizeAutoFit(row);
    },
    [onResizeAutoFit, row],
  );

  return (
    <div
      className={
        canvasOnly
          ? "relative flex items-center justify-center select-none text-transparent"
          : "relative flex items-center justify-center bg-gray-50 border-r border-b border-gray-300 text-[12px] font-medium text-gray-600 select-none"
      }
      style={{ width: `${ROW_HEADER_WIDTH}px`, height: `${height}px` }}
      data-testid={`row-header-cell-${row}`}
      onMouseDown={onHeaderMouseDown}
      onContextMenu={(event) => onContextMenu?.(row, event)}
    >
      {row + 1}
      <div
        data-testid={`row-resize-handle-${row}`}
        className="pointer-events-auto absolute left-0 right-0 bottom-0 h-[4px] cursor-row-resize hover:bg-blue-400/25 z-10"
        onMouseDown={onResizeMouseDown}
        onDoubleClick={onResizeDoubleClick}
      />
    </div>
  );
});
