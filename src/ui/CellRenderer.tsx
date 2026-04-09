import { memo, type CSSProperties } from "react";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import {
  useCellData,
  useIsActiveCell,
  useIsSelected,
} from "../store/selectors";
import type { CellData } from "../engine/core/types";
import { isError } from "../engine/core/errors";
import { formatCellValue } from "./cell-display";

interface CellRendererProps {
  row: number;
  col: number;
}

const GRID_BORDER_COLOR = "#e5e7eb";
const GRID_BORDER_WIDTH = 1;

interface BorderStroke {
  color: string;
  width: number;
}

function buildBorderOverlayStyle(strokes: {
  top?: BorderStroke;
  right?: BorderStroke;
  bottom?: BorderStroke;
  left?: BorderStroke;
}): CSSProperties {
  const images: string[] = [];
  const sizes: string[] = [];
  const positions: string[] = [];

  const push = (stroke: BorderStroke | undefined, side: "top" | "right" | "bottom" | "left") => {
    if (!stroke || stroke.width <= 0) return;
    images.push(`linear-gradient(${stroke.color}, ${stroke.color})`);
    switch (side) {
      case "top":
        sizes.push(`calc(100% + ${stroke.width}px) ${stroke.width}px`);
        positions.push(`calc(0px - ${stroke.width / 2}px) top`);
        break;
      case "right":
        sizes.push(`${stroke.width}px 100%`);
        positions.push(`calc(100% - ${stroke.width / 2}px) top`);
        break;
      case "bottom":
        sizes.push(`calc(100% + ${stroke.width}px) ${stroke.width}px`);
        positions.push(`calc(0px - ${stroke.width / 2}px) bottom`);
        break;
      case "left":
        sizes.push(`${stroke.width}px 100%`);
        positions.push(`calc(0px - ${stroke.width / 2}px) top`);
        break;
    }
  };

  push(strokes.top, "top");
  push(strokes.right, "right");
  push(strokes.bottom, "bottom");
  push(strokes.left, "left");

  if (images.length === 0) return {};

  return {
    backgroundImage: images.join(", "),
    backgroundSize: sizes.join(", "),
    backgroundPosition: positions.join(", "),
    backgroundRepeat: "no-repeat",
  };
}

function getAlign(cell: CellData | undefined): string {
  if (cell?.format?.align) return cell.format.align;
  if (!cell) return "left";
  return typeof cell.value === "number" ? "right" : "left";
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
  const isActive = useIsActiveCell(row, col);
  const isSelected = useIsSelected(row, col);
  const isEditing = useSpreadsheetStore((s) =>
    s.editingCell !== null && s.editingCell.row === row && s.editingCell.col === col,
  );

  const displayValue = isEditing ? "" : formatCellValue(cell);
  const align = getAlign(cell);
  const hasError = cell?.value && isError(cell.value);
  const borderOverlayStyle = buildBorderOverlayStyle({
    top: row === 0
      ? { color: GRID_BORDER_COLOR, width: GRID_BORDER_WIDTH }
      : undefined,
    right: { color: GRID_BORDER_COLOR, width: GRID_BORDER_WIDTH },
    bottom: { color: GRID_BORDER_COLOR, width: GRID_BORDER_WIDTH },
    left: col === 0
      ? { color: GRID_BORDER_COLOR, width: GRID_BORDER_WIDTH }
      : undefined,
  });

  return (
    <div
      className="relative flex h-full w-full items-center overflow-hidden px-1 text-[13px] select-none"
      style={{
        justifyContent: getJustifyContent(align),
        fontWeight: cell?.format?.bold ? "bold" : "normal",
        fontStyle: cell?.format?.italic ? "italic" : "normal",
        color: hasError ? "#cc0000" : (cell?.format?.textColor ?? "inherit"),
        backgroundColor: isActive ? "#fff" : (cell?.format?.bgColor ?? (isSelected ? "#e8f0fe" : "white")),
        ...borderOverlayStyle,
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
