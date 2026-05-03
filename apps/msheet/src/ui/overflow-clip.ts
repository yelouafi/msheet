import type { CellData, CellWrapStyle } from "@msheet/core/types";
import type { FormattedCellDisplay } from "@msheet/formula/display-format";
import type { GridLayoutMetrics } from "@msheet/grid-layout";
import type { RectBounds } from "@msheet/core/bounds";
import type { CellReadModel } from "@msheet/session";
import { getCellTextAlign } from "./cell-text-layout";

type CellDisplayResolver = (cell: CellData | undefined) => FormattedCellDisplay;
type CellReadModelResolver = (row: number, col: number) => CellReadModel;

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
  layout: GridLayoutMetrics,
  bounds: RectBounds,
  rect: {
    left: number;
    width: number;
  },
  cell: CellData | undefined,
  wrapStyle: CellWrapStyle,
  resolveDisplay: CellDisplayResolver,
  resolveCellReadModel: CellReadModelResolver,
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

    const model = resolveCellReadModel(bounds.topLeft.row, col);
    if (model.isMerged) return true;

    const neighbor = model.cell;
    if (getCellBackgroundColor(neighbor, model.isActive, model.isSelected) !== null) {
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
