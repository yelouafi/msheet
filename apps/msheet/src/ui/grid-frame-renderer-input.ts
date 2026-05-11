import { getCellTextAlign } from "./cell-text-layout";
import { getOverflowTextClipRect } from "./overflow-clip";
import { gridRenderController } from "./grid-render-controller";
import type {
  GridFrameCellsSource,
  GridFrameHeaderSource,
  GridFrameOverlaySource,
  GridFrameTableSource,
} from "./grid-frame-source";
import type { GridLayoutMetrics } from "./spreadsheet-ui-layout";
import {
  createCellDisplayResolver,
  EMPTY_CELL_DISPLAY,
  getCellDisplayTextColor,
  type CellReadModel,
} from "./spreadsheet-ui-session";
import {
  createGridFrameSnapshotSourceFromSections,
  type CanvasCellSourceProvider,
  type GridFrameSnapshotSource as RendererFrameInput,
} from "./spreadsheet-ui-renderer";

export interface CreateRendererFrameInput {
  cells: GridFrameCellsSource;
  headers: GridFrameHeaderSource;
  layout: GridLayoutMetrics;
  overlays: GridFrameOverlaySource;
  tables: GridFrameTableSource;
}

export function createRendererFrameInput({
  cells,
  headers,
  layout,
  overlays,
  tables,
}: CreateRendererFrameInput): RendererFrameInput<CellReadModel> {
  return createGridFrameSnapshotSourceFromSections({
    cells: {
      cellSourceProvider: createRendererCellSourceProvider(layout, cells),
    },
    headers: {
      headerSelection: headers.selection,
    },
    overlays: {
      borderOverlayKeys: overlays.borderKeys,
      clipboardModel: overlays.clipboard,
      fillModel: overlays.fill,
      refHighlightModel: overlays.referenceHighlights,
    },
    tables: {
      tableModel: tables.model,
    },
  });
}

function createRendererCellSourceProvider(
  layout: GridLayoutMetrics,
  cells: GridFrameCellsSource,
): CanvasCellSourceProvider<CellReadModel> {
  const {
    dateOrderPreference,
    decimalSeparator,
    functionLanguage,
    locale,
    thousandsSeparator,
  } = cells.displaySettings;
  const resolveDisplay = createCellDisplayResolver(
    locale,
    dateOrderPreference,
    decimalSeparator,
    thousandsSeparator,
    functionLanguage,
  );
  const resolveModelDisplay = (model: CellReadModel) =>
    model.isEditing ? EMPTY_CELL_DISPLAY : resolveDisplay(model.cell);

  return gridRenderController.createCanvasCellSourceProvider({
    layout,
    reader: cells.reader,
    resolveDisplayText: (model) => resolveModelDisplay(model).text,
    resolveTextAlign: (model) => getCellTextAlign(model.cell),
    resolveTextClipRect: ({ model, rect, resolveCellReadModel }) =>
      getOverflowTextClipRect(
        layout,
        model.bounds,
        rect,
        model.cell,
        gridRenderController.getCanvasCellWrapStyle(model.cell),
        resolveDisplay,
        resolveCellReadModel,
      ),
    resolveTextColorOverride: (model) =>
      getCellDisplayTextColor(model.cell, resolveModelDisplay(model), "") || null,
  });
}
