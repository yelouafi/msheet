import { memo, useCallback } from "react";
import { ROW_HEADER_WIDTH } from "../engine/config";

interface RowHeaderProps {
  row: number;
  height: number;
  onResizeStart: (row: number, startClientY: number, startHeight: number) => void;
  onResizeAutoFit: (row: number) => void;
}

export const RowHeaderCell = memo(function RowHeaderCell({
  row,
  height,
  onResizeStart,
  onResizeAutoFit,
}: RowHeaderProps) {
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
      className="relative flex items-center justify-center bg-gray-50 border-r border-b border-gray-300 text-[12px] font-medium text-gray-600 select-none"
      style={{ width: `${ROW_HEADER_WIDTH}px`, height: `${height}px` }}
    >
      {row + 1}
      <div
        data-testid={`row-resize-handle-${row}`}
        className="absolute left-0 right-0 bottom-0 h-[4px] cursor-row-resize hover:bg-blue-400 z-10"
        onMouseDown={onResizeMouseDown}
        onDoubleClick={onResizeDoubleClick}
      />
    </div>
  );
});
