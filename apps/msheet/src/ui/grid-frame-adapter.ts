import type { FreezePaneMetrics } from "./freeze-pane-layout";
import { gridRenderController } from "./grid-render-controller";
import type {
  GridFrameCellsSource,
  GridFrameHeaderSource,
  GridFrameOverlaySource,
  GridFrameTableSource,
} from "./grid-frame-source";
import { getCellTextAlign } from "./cell-text-layout";
import { getOverflowTextClipRect } from "./overflow-clip";
import type {
  GridLayoutMetrics,
  GridWindow,
} from "./spreadsheet-ui-layout";
import {
  createCellDisplayResolver,
  EMPTY_CELL_DISPLAY,
  getCellDisplayTextColor,
  type AutofillPlan,
  type CellReadModel,
} from "./spreadsheet-ui-session";
import type {
  CanvasCellSourceProvider,
  GridFrameModel,
  GridFrameSnapshotSource as RendererFrameInput,
  GridInteractionFrameModel,
  GridRenderTransaction,
  TableResizePreview,
} from "./spreadsheet-ui-renderer";

export interface GridFrameModelAdapterInput {
  cells: GridFrameCellsSource;
  fillPreview: AutofillPlan | null;
  freeze: FreezePaneMetrics;
  headers: GridFrameHeaderSource;
  layout: GridLayoutMetrics;
  overlays: GridFrameOverlaySource;
  renderTransaction: GridRenderTransaction;
  tables: GridFrameTableSource;
  tableResizePreview: TableResizePreview | null;
  visibleWindow: GridWindow;
}

export interface GridInteractionFrameModelAdapterInput {
  layout: GridLayoutMetrics;
  overlays: GridFrameOverlaySource;
  renderTransaction: GridRenderTransaction;
  tables: GridFrameTableSource;
  tableResizePreview: TableResizePreview | null;
}

export function createGridFrameModelFromSections({
  cells,
  fillPreview,
  freeze,
  headers,
  layout,
  overlays,
  renderTransaction,
  tables,
  tableResizePreview,
  visibleWindow,
}: GridFrameModelAdapterInput): GridFrameModel {
  const rendererFrameInput = createRendererFrameInput({
    cells,
    headers,
    layout,
    overlays,
    tables,
  });

  return gridRenderController.createFrameSnapshot({
    freeze,
    layout,
    previewBounds: fillPreview?.expanded ?? null,
    renderTransaction,
    source: rendererFrameInput,
    tableResizePreview,
    visibleWindow,
  });
}

export function createGridInteractionFrameModelFromSections({
  layout,
  overlays,
  renderTransaction,
  tables,
  tableResizePreview,
}: GridInteractionFrameModelAdapterInput): GridInteractionFrameModel {
  return gridRenderController.createInteractionFrame({
    fillModel: overlays.fill,
    layout,
    renderTransaction,
    tableModel: tables.model,
    tableResizePreview,
  });
}

interface CreateRendererFrameInput {
  cells: GridFrameCellsSource;
  headers: GridFrameHeaderSource;
  layout: GridLayoutMetrics;
  overlays: GridFrameOverlaySource;
  tables: GridFrameTableSource;
}

function createRendererFrameInput({
  cells,
  headers,
  layout,
  overlays,
  tables,
}: CreateRendererFrameInput): RendererFrameInput<CellReadModel> {
  return {
    borderOverlayKeys: overlays.borderKeys,
    cellSourceProvider: createRendererCellSourceProvider(layout, cells),
    clipboardModel: overlays.clipboard,
    fillModel: overlays.fill,
    headerSelection: headers.selection,
    refHighlightModel: overlays.referenceHighlights,
    tableModel: tables.model,
  };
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
