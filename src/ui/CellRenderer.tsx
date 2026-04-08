import { memo } from "react";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import {
  useCellData,
  useCellMergeState,
  useIsActiveCell,
  useSelectionEdge,
  EDGE_TOP,
  EDGE_BOTTOM,
  EDGE_LEFT,
  EDGE_RIGHT,
} from "../store/selectors";
import { cellKey } from "../engine/core/cell-address";
import { resolveMergeAnchor } from "../engine/merge-model";
import type { CellData } from "../engine/core/types";
import { isError } from "../engine/core/errors";
import { formatCellValue } from "./cell-display";

interface CellRendererProps {
  row: number;
  col: number;
}

const GRID_BORDER = "1px solid #e5e7eb";
const CUSTOM_BORDER = "1px solid #111827";
const SELECTION_BORDER = "1px solid #1a73e8";

function getAlign(cell: CellData | undefined): string {
  if (cell?.format?.align) return cell.format.align;
  if (!cell) return "left";
  const v = cell.value;
  if (typeof v === "number") return "right";
  return "left";
}

function getJustifyContent(
  align: string,
): "flex-start" | "center" | "flex-end" {
  if (align === "center") return "center";
  if (align === "right") return "flex-end";
  return "flex-start";
}

export const CellRenderer = memo(function CellRenderer({ row, col }: CellRendererProps) {
  const cell = useCellData(row, col);
  const merge = useCellMergeState(row, col);
  const isActive = useIsActiveCell(row, col);
  const isEditing = useSpreadsheetStore((s) =>
    s.editingCell !== null && s.editingCell.row === row && s.editingCell.col === col,
  );
  const edge = useSelectionEdge(row, col);
  const isSelected = edge !== 0;
  const adjacentBorderMask = useSpreadsheetStore((s) => {
    const sheet = s.sheets[s.activeSheetId];
    const anchor = merge.anchor;
    const bottomRow = anchor.row + merge.rowSpan - 1;
    const rightCol = anchor.col + merge.colSpan - 1;
    const below =
      bottomRow + 1 < s.config.rows
        ? resolveMergeAnchor(sheet, { row: bottomRow + 1, col: anchor.col })
        : null;
    const right =
      rightCol + 1 < s.config.cols
        ? resolveMergeAnchor(sheet, { row: anchor.row, col: rightCol + 1 })
        : null;

    let mask = 0;
    if (below && sheet?.cells[cellKey(below.row, below.col)]?.format?.borderTop) {
      mask |= 1;
    }
    if (right && sheet?.cells[cellKey(right.row, right.col)]?.format?.borderLeft) {
      mask |= 2;
    }
    return mask;
  });

  if (merge.isCovered) return null;

  const displayValue = isEditing ? "" : formatCellValue(cell);
  const align = getAlign(cell);
  const hasError = cell?.value && isError(cell.value);
  const belowHasTopBorder = (adjacentBorderMask & 1) !== 0;
  const rightHasLeftBorder = (adjacentBorderMask & 2) !== 0;
  const borderTop =
    edge & EDGE_TOP
      ? SELECTION_BORDER
      : cell?.format?.borderTop
        ? CUSTOM_BORDER
        : row === 0
          ? GRID_BORDER
          : undefined;
  const borderRight =
    edge & EDGE_RIGHT
      ? SELECTION_BORDER
      : rightHasLeftBorder
        ? undefined
        : cell?.format?.borderRight
          ? CUSTOM_BORDER
          : GRID_BORDER;
  const borderBottom =
    edge & EDGE_BOTTOM
      ? SELECTION_BORDER
      : belowHasTopBorder
        ? undefined
        : cell?.format?.borderBottom
          ? CUSTOM_BORDER
          : GRID_BORDER;
  const borderLeft =
    edge & EDGE_LEFT
      ? SELECTION_BORDER
      : cell?.format?.borderLeft
        ? CUSTOM_BORDER
        : col === 0
          ? GRID_BORDER
          : undefined;

  return (
    <div
      className="relative flex h-full w-full items-center overflow-hidden px-1 text-[13px] select-none"
      style={{
        justifyContent: getJustifyContent(align),
        fontWeight: cell?.format?.bold ? "bold" : "normal",
        fontStyle: cell?.format?.italic ? "italic" : "normal",
        color: hasError ? "#cc0000" : (cell?.format?.textColor ?? "inherit"),
        backgroundColor: isActive ? "#fff" : (cell?.format?.bgColor ?? (isSelected ? "#e8f0fe" : "white")),
        boxShadow: isActive ? "inset 0 0 0 1px #1a73e8" : undefined,
        borderTop,
        borderRight,
        borderBottom,
        borderLeft,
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
