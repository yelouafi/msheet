import { memo } from "react";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import { useCellData, useIsActiveCell, useSelectionEdge, EDGE_TOP, EDGE_BOTTOM, EDGE_LEFT, EDGE_RIGHT } from "../store/selectors";
import { isError } from "../engine/core/errors";
import type { CellData } from "../engine/core/types";

interface CellRendererProps {
  row: number;
  col: number;
}

function formatValue(cell: CellData | undefined): string {
  if (!cell) return "";
  const v = cell.value;
  if (v === null || v === undefined) return "";
  if (isError(v)) return v.toString();
  if (typeof v === "boolean") return v ? "TRUE" : "FALSE";
  if (typeof v === "number") {
    if (cell.format?.numberFormat) {
      return v.toLocaleString();
    }
    return String(v);
  }
  return String(v);
}

function getAlign(cell: CellData | undefined): string {
  if (cell?.format?.align) return cell.format.align;
  if (!cell) return "left";
  const v = cell.value;
  if (typeof v === "number") return "right";
  return "left";
}

export const CellRenderer = memo(function CellRenderer({ row, col }: CellRendererProps) {
  const cell = useCellData(row, col);
  const isActive = useIsActiveCell(row, col);
  const isEditing = useSpreadsheetStore((s) =>
    s.editingCell !== null && s.editingCell.row === row && s.editingCell.col === col,
  );
  const edge = useSelectionEdge(row, col);
  const isSelected = edge !== 0;

  const displayValue = isEditing ? "" : formatValue(cell);
  const align = getAlign(cell);
  const hasError = cell?.value && isError(cell.value);

  return (
    <div
      className="relative overflow-hidden text-ellipsis whitespace-nowrap px-1 text-[13px] border-r border-b border-gray-200 h-full leading-[22px] select-none"
      style={{
        textAlign: align as "left" | "center" | "right",
        fontWeight: cell?.format?.bold ? "bold" : "normal",
        fontStyle: cell?.format?.italic ? "italic" : "normal",
        color: hasError ? "#cc0000" : (cell?.format?.textColor ?? "inherit"),
        backgroundColor: isActive ? "#fff" : (cell?.format?.bgColor ?? (isSelected ? "#e8f0fe" : "white")),
        boxShadow: isActive ? "inset 0 0 0 2px #1a73e8" : undefined,
        borderTop: (edge & EDGE_TOP) ? "2px solid #1a73e8" : undefined,
        borderBottom: (edge & EDGE_BOTTOM) ? "2px solid #1a73e8" : undefined,
        borderLeft: (edge & EDGE_LEFT) ? "2px solid #1a73e8" : undefined,
        borderRight: (edge & EDGE_RIGHT) ? "2px solid #1a73e8" : undefined,
      }}
      data-row={row}
      data-col={col}
    >
      {displayValue}
    </div>
  );
});
