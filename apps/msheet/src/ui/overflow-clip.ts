import type { GridLayoutMetrics } from "./spreadsheet-ui-layout";
import { gridRenderController } from "./grid-render-controller";
import type { CanvasOverflowClipCellModel } from "./spreadsheet-ui-renderer";
import type {
  CellData,
  CellDisplayResolver,
  CellReadModel,
  CellWrapStyle,
  RectBounds,
} from "./spreadsheet-ui-session";
import { getCellTextAlign } from "./cell-text-layout";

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
  const resolveCell = (row: number, col: number): CanvasOverflowClipCellModel => {
    const model = resolveCellReadModel(row, col);
    const neighbor = model.cell;
    const isBlank = isCellDefinitelyBlankForDisplay(neighbor);
    return {
      backgroundColor: getCellBackgroundColor(neighbor, model.isActive, model.isSelected),
      dataBar: neighbor?.format?.dataBar,
      displayText: isBlank ? "" : resolveDisplay(neighbor).text,
      isBlank,
      isMerged: model.isMerged,
    };
  };

  return gridRenderController.getCanvasOverflowTextClipRect({
    bounds,
    layout,
    rect,
    resolveCell,
    textAlign: getCellTextAlign(cell),
    wrapStyle,
  });
}
