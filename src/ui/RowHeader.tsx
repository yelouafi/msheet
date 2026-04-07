import { memo, useCallback, useRef } from "react";
import { ROW_HEADER_WIDTH } from "../engine/config";
import { useSpreadsheetStore } from "../store/spreadsheet-store";

interface RowHeaderProps {
  row: number;
  height: number;
}

export const RowHeaderCell = memo(function RowHeaderCell({ row, height }: RowHeaderProps) {
  const setRowHeight = useSpreadsheetStore((s) => s.setRowHeight);
  const dragRef = useRef<{ startY: number; startHeight: number } | null>(null);

  const onResizeMouseDown = useCallback(
    (e: React.MouseEvent) => {
      e.preventDefault();
      e.stopPropagation();
      dragRef.current = { startY: e.clientY, startHeight: height };

      const onMouseMove = (ev: MouseEvent) => {
        if (!dragRef.current) return;
        const delta = ev.clientY - dragRef.current.startY;
        setRowHeight(row, dragRef.current.startHeight + delta);
      };

      const onMouseUp = () => {
        dragRef.current = null;
        document.removeEventListener("mousemove", onMouseMove);
        document.removeEventListener("mouseup", onMouseUp);
      };

      document.addEventListener("mousemove", onMouseMove);
      document.addEventListener("mouseup", onMouseUp);
    },
    [row, height, setRowHeight],
  );

  return (
    <div
      className="relative flex items-center justify-center bg-gray-50 border-r border-b border-gray-300 text-[12px] font-medium text-gray-600 select-none"
      style={{ width: `${ROW_HEADER_WIDTH}px`, height: `${height}px` }}
    >
      {row + 1}
      <div
        className="absolute left-0 right-0 bottom-0 h-[4px] cursor-row-resize hover:bg-blue-400 z-10"
        onMouseDown={onResizeMouseDown}
      />
    </div>
  );
});
