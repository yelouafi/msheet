import { memo, useCallback, useRef } from "react";
import { colToLetter } from "../engine/core/cell-address";
import { useSpreadsheetStore } from "../store/spreadsheet-store";

interface ColumnHeaderProps {
  col: number;
  width: number;
}

export const ColumnHeaderCell = memo(function ColumnHeaderCell({ col, width }: ColumnHeaderProps) {
  const setColumnWidth = useSpreadsheetStore((s) => s.setColumnWidth);
  const dragRef = useRef<{ startX: number; startWidth: number } | null>(null);

  const onResizeMouseDown = useCallback(
    (e: React.MouseEvent) => {
      e.preventDefault();
      e.stopPropagation();
      dragRef.current = { startX: e.clientX, startWidth: width };

      const onMouseMove = (ev: MouseEvent) => {
        if (!dragRef.current) return;
        const delta = ev.clientX - dragRef.current.startX;
        setColumnWidth(col, dragRef.current.startWidth + delta);
      };

      const onMouseUp = () => {
        dragRef.current = null;
        document.removeEventListener("mousemove", onMouseMove);
        document.removeEventListener("mouseup", onMouseUp);
      };

      document.addEventListener("mousemove", onMouseMove);
      document.addEventListener("mouseup", onMouseUp);
    },
    [col, width, setColumnWidth],
  );

  return (
    <div
      className="relative flex items-center justify-center bg-gray-50 border-r border-b border-gray-300 text-[12px] font-medium text-gray-600 select-none"
      style={{ width: `${width}px` }}
    >
      {colToLetter(col)}
      <div
        className="absolute right-0 top-0 bottom-0 w-[4px] cursor-col-resize hover:bg-blue-400 z-10"
        onMouseDown={onResizeMouseDown}
      />
    </div>
  );
});

export function ColumnHeaders({ cols, getWidth }: { cols: number; getWidth: (col: number) => number }) {
  return (
    <div className="flex">
      {Array.from({ length: cols }, (_, col) => (
        <ColumnHeaderCell key={col} col={col} width={getWidth(col)} />
      ))}
    </div>
  );
}
