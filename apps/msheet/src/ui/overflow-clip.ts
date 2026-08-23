import type { GridLayoutMetrics } from "./spreadsheet-ui-layout";
import { getGridOverflowTextClipRectForReader } from "./spreadsheet-ui-renderer";
import type {
  CellReadView,
  CellDisplayResolver,
  CellReadModel,
  CellWrapStyle,
  RectBounds,
} from "./spreadsheet-ui-session";
import { getCellTextAlign } from "./cell-text-layout";

type CellReadModelResolver = (row: number, col: number) => CellReadModel;

export function getCellBackgroundColor(
  cell: CellReadView | undefined,
  isActive: boolean,
  isSelected: boolean,
): string | null {
  if (cell?.format?.bgColor) return cell.format.bgColor;
  if (isActive) return "#fff";
  if (isSelected) return "#e8f0fe";
  return null;
}

function isCellDefinitelyBlankForDisplay(cell: CellReadView | undefined): boolean {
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
  cell: CellReadView | undefined,
  wrapStyle: CellWrapStyle,
  resolveDisplay: CellDisplayResolver,
  resolveCellReadModel: CellReadModelResolver,
): {
  left: number;
  width: number;
} {
  return getGridOverflowTextClipRectForReader({
    bounds,
    layout,
    rect,
    resolveCellBackgroundColor: (model) =>
      getCellBackgroundColor(model.cell, model.isActive, model.isSelected),
    resolveCellDataBar: (model) => model.cell?.format?.dataBar,
    resolveCellDisplayText: (model) => resolveDisplay(model.cell).text,
    resolveCellIsBlank: (model) => isCellDefinitelyBlankForDisplay(model.cell),
    resolveCellIsMerged: (model) => model.isMerged,
    resolveCellReadModel,
    textAlign: getCellTextAlign(cell),
    wrapStyle,
  });
}
