import {
  getEffectiveCellData,
  type ConditionalFormatEvaluationOptions,
} from "@msheet/conditional-formatting";
import type { CellData, CellWrapStyle, SelectionState, Worksheet } from "@msheet/core/types";
import type { FormattedCellDisplay } from "@msheet/formula/display-format";
import { isBoundsInSelection, type GridLayoutMetrics } from "@msheet/grid-layout";
import { getMergeInfo } from "@msheet/core/merges";
import type { RectBounds } from "@msheet/core/bounds";
import { getCellTextAlign } from "./cell-text-layout";

type CellDisplayResolver = (cell: CellData | undefined) => FormattedCellDisplay;

export function getCellBackgroundColor(
  cell: CellData | undefined,
  isActive: boolean,
  isSelected: boolean,
): string | null {
  if (cell?.format?.bgColor) return cell.format.bgColor;
  if (isActive) return "#fff";
  if (isSelected) return "#e8f0fe";
  return null;
}

function isCellDefinitelyBlankForDisplay(cell: CellData | undefined): boolean {
  if (!cell) return true;
  if (cell.input !== "") return false;
  if (cell.format?.displayFormat) return false;
  return cell.value === null || cell.value === undefined || cell.value === "";
}

export function getOverflowTextClipRect(
  sheet: Worksheet,
  layout: GridLayoutMetrics,
  bounds: RectBounds,
  rect: {
    left: number;
    width: number;
  },
  cell: CellData | undefined,
  selection: SelectionState,
  wrapStyle: CellWrapStyle,
  resolveDisplay: CellDisplayResolver,
  conditionalFormatOptions?: ConditionalFormatEvaluationOptions,
): {
  left: number;
  width: number;
} {
  if (wrapStyle !== "overflow") {
    return {
      left: rect.left,
      width: rect.width,
    };
  }

  const textAlign = getCellTextAlign(cell);
  const totalCols = Math.max(0, layout.columnBoundaries.length - 1);
  let clipLeft = rect.left;
  let clipRight = rect.left + rect.width;

  const isBlocked = (col: number): boolean => {
    if (col < 0 || col >= totalCols) return true;

    const merge = getMergeInfo(sheet, { row: bounds.topLeft.row, col });
    if (merge) return true;

    const neighbor = getEffectiveCellData(
      sheet,
      { row: bounds.topLeft.row, col },
      conditionalFormatOptions,
    );
    const isActive =
      selection.activeCell.row === bounds.topLeft.row &&
      selection.activeCell.col === col;
    const isSelected = isBoundsInSelection({
      topLeft: { row: bounds.topLeft.row, col },
      bottomRight: { row: bounds.topLeft.row, col },
    }, selection);
    if (getCellBackgroundColor(neighbor, isActive, isSelected) !== null) {
      return true;
    }
    if (neighbor?.format?.dataBar) {
      return true;
    }
    if (isCellDefinitelyBlankForDisplay(neighbor)) {
      return false;
    }

    return resolveDisplay(neighbor).text !== "";
  };

  if (textAlign !== "right") {
    for (let col = bounds.bottomRight.col + 1; col < totalCols; col++) {
      if (isBlocked(col)) break;
      clipRight = layout.columnBoundaries[col + 1] ?? clipRight;
    }
  }

  if (textAlign !== "left") {
    for (let col = bounds.topLeft.col - 1; col >= 0; col--) {
      if (isBlocked(col)) break;
      clipLeft = layout.columnBoundaries[col] ?? clipLeft;
    }
  }

  return {
    left: clipLeft,
    width: Math.max(rect.width, clipRight - clipLeft),
  };
}
