import type { GridLayoutMetrics } from "@msheet/grid-layout";
import type {
  GridRendererCellSource,
} from "./grid-renderer-input";
import {
  getCanvasCellWrapStyle,
} from "./sheet-canvas-cell-style";
import {
  getCanvasOverflowTextClipRectForReader,
} from "./sheet-canvas-overflow-clip";
import type {
  CanvasCell,
} from "./sheet-canvas-types";
import type {
  CanvasCellSourceReadModel,
} from "./sheet-canvas-cell-model";
import { getCanvasPivotTableCellStyle } from "./sheet-canvas-pivot-table-style";
import { DEFAULT_HYPERLINK_TEXT_COLOR } from "./hyperlink-style";
import type {
  GridRendererSessionCellDisplay,
  GridRendererSessionCellsSource,
} from "./grid-renderer-session";
import type { GridReadCell } from "./grid-read-types";

const EMPTY_GRID_RENDERER_CELL_DISPLAY: GridRendererSessionCellDisplay =
  Object.freeze({ text: "" });

export function createGridRendererCellSource<
  TReadModel extends CanvasCellSourceReadModel,
  TReadContext,
>(
  layout: GridLayoutMetrics,
  cells: GridRendererSessionCellsSource<TReadModel, TReadContext>,
  scale: number = 1,
  showFormulas: boolean = false,
): GridRendererCellSource<TReadModel, TReadContext> {
  const resolveModelDisplay = (model: TReadModel) =>
    model.isEditing || (model.checkbox && model.checkbox.state !== "invalid")
      ? EMPTY_GRID_RENDERER_CELL_DISPLAY
      : showFormulas && isFormulaInputForDisplay(model.cell?.input ?? "")
        ? { text: model.cell?.input ?? "" }
      : cells.resolveCellDisplay(model.cell);

  return {
    cacheScope: cells,
    renderKey: `${cells.renderKey}:show-formulas:${showFormulas ? "on" : "off"}`,
    reader: cells.reader,
    scale,
    resolveDisplayText: (model) => resolveModelDisplay(model).text,
    resolveTextAlign: (model) => cells.resolveCellTextAlign(model.cell),
    resolveTextClipRect: ({ model, rect, resolveCellReadModel }) =>
      getCanvasOverflowTextClipRectForReader({
        bounds: model.bounds,
        layout,
        rect,
        resolveCellBackgroundColor: (readModel) =>
          getGridRendererCellBackgroundColor(
            readModel.cell,
            readModel.pivotTableStyle,
          ),
        resolveCellDataBar: (readModel) => readModel.cell?.format?.dataBar,
        resolveCellIconSet: (readModel) => readModel.cell?.format?.iconSet,
        resolveCellDisplayText: (readModel) => resolveModelDisplay(readModel).text,
        resolveCellIsBlank: (readModel) =>
          Boolean(readModel.checkbox && readModel.checkbox.state !== "invalid")
          || isGridRendererCellBlankForDisplay(readModel.cell),
        resolveCellIsMerged: (readModel) => isGridRendererCellMerged(readModel),
        resolveCellBlocksOverflow: (readModel) => Boolean(readModel.checkbox && readModel.checkbox.state !== "invalid" && !readModel.isEditing),
        resolveCellReadModel,
        textAlign: cells.resolveCellTextAlign(model.cell),
        wrapStyle: getCanvasCellWrapStyle(model.cell),
      }),
    resolveTextColorOverride: (model) =>
      cells.resolveCellTextColor(model.cell, resolveModelDisplay(model))
      || (model.cell?.hyperlink ? DEFAULT_HYPERLINK_TEXT_COLOR : null),
  };
}

function isFormulaInputForDisplay(input: string): boolean {
  const prefix = input.trimStart()[0];
  return prefix === "=" || prefix === "+";
}

function getGridRendererCellBackgroundColor(
  cell: GridReadCell | undefined,
  pivotTableStyle: CanvasCellSourceReadModel["pivotTableStyle"],
): string | null {
  if (cell?.format?.bgColor) return cell.format.bgColor;
  const pivotBackground =
    getCanvasPivotTableCellStyle(pivotTableStyle)?.backgroundColor;
  if (pivotBackground) return pivotBackground;
  return null;
}

function isGridRendererCellBlankForDisplay(cell: GridReadCell | undefined): boolean {
  if (!cell) return true;
  if (cell.input !== "") return false;
  if (cell.format?.displayFormat) return false;
  return cell.value === null || cell.value === undefined || cell.value === "";
}

function isGridRendererCellMerged(model: CanvasCellSourceReadModel): boolean {
  return Boolean(
    "isMerged" in model
    && (model as Partial<{ isMerged: boolean }>).isMerged,
  );
}

export type GridRendererCellTextAlign = CanvasCell["textAlign"];
