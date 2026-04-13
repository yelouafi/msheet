import { memo } from "react";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import {
  useCellData,
  useIsActiveCell,
  useIsSelected,
} from "../store/selectors";
import type { CellData } from "../engine/core/types";
import { isError } from "../engine/core/errors";
import { formatCellValue } from "./cell-display";
import {
  CELL_PADDING_Y,
  getCellTextAlign,
  getCellVerticalAlign,
} from "./cell-text-layout";

interface CellRendererProps {
  row: number;
  col: number;
}

function getAlign(cell: CellData | undefined): string {
  return getCellTextAlign(cell);
}

function getJustifyContent(
  align: string,
): "flex-start" | "center" | "flex-end" {
  if (align === "center") return "center";
  if (align === "right") return "flex-end";
  return "flex-start";
}

function getAlignItems(
  verticalAlign: "top" | "middle" | "bottom",
): "flex-start" | "center" | "flex-end" {
  if (verticalAlign === "top") return "flex-start";
  if (verticalAlign === "bottom") return "flex-end";
  return "center";
}

export const CellRenderer = memo(function CellRenderer({ row, col }: CellRendererProps) {
  const cell = useCellData(row, col);
  const isActive = useIsActiveCell(row, col);
  const isSelected = useIsSelected(row, col);
  const isEditing = useSpreadsheetStore((s) =>
    s.editingCell !== null && s.editingCell.row === row && s.editingCell.col === col,
  );

  const displayValue = isEditing ? "" : formatCellValue(cell);
  const align = getAlign(cell);
  const verticalAlign = getCellVerticalAlign(cell);
  const hasError = cell?.value && isError(cell.value);

  return (
    <div
      className="relative flex h-full w-full overflow-hidden px-1 text-[13px] select-none"
      style={{
        justifyContent: getJustifyContent(align),
        alignItems: getAlignItems(verticalAlign),
        fontWeight: cell?.format?.bold ? "bold" : "normal",
        fontStyle: cell?.format?.italic ? "italic" : "normal",
        color: hasError ? "#cc0000" : (cell?.format?.textColor ?? "inherit"),
        backgroundColor: isActive ? "#fff" : (cell?.format?.bgColor ?? (isSelected ? "#e8f0fe" : "white")),
        paddingTop: `${CELL_PADDING_Y}px`,
        paddingBottom: `${CELL_PADDING_Y}px`,
      }}
    >
      <div
        className="w-full break-words whitespace-pre-wrap leading-5"
        style={{ textAlign: align as "left" | "center" | "right" }}
      >
        {displayValue}
      </div>
    </div>
  );
});
