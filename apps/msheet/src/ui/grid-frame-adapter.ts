import type { FreezePaneMetrics } from "./freeze-pane-layout";
import { gridRenderController } from "./grid-render-controller";
import type { GridFrameSource } from "./grid-frame-source";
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
  GridFrameSnapshotSource as RendererGridFrameSource,
  GridInteractionFrameModel,
  GridRenderTransaction,
  TableResizePreview,
} from "./spreadsheet-ui-renderer";

export interface GridFrameModelAdapterInput {
  fillPreview: AutofillPlan | null;
  freeze: FreezePaneMetrics;
  layout: GridLayoutMetrics;
  renderTransaction: GridRenderTransaction;
  source: GridFrameSource;
  tableResizePreview: TableResizePreview | null;
  visibleWindow: GridWindow;
}

export interface GridInteractionFrameModelAdapterInput {
  layout: GridLayoutMetrics;
  renderTransaction: GridRenderTransaction;
  source: GridFrameSource;
  tableResizePreview: TableResizePreview | null;
}

export function createGridFrameModelFromSource({
  fillPreview,
  freeze,
  layout,
  renderTransaction,
  source,
  tableResizePreview,
  visibleWindow,
}: GridFrameModelAdapterInput): GridFrameModel {
  return gridRenderController.createFrameSnapshot({
    freeze,
    layout,
    previewBounds: fillPreview?.expanded ?? null,
    renderTransaction,
    source: createRendererFrameSource(layout, source),
    tableResizePreview,
    visibleWindow,
  });
}

export function createGridInteractionFrameModelFromSource({
  layout,
  renderTransaction,
  source,
  tableResizePreview,
}: GridInteractionFrameModelAdapterInput): GridInteractionFrameModel {
  return gridRenderController.createInteractionFrame({
    fillModel: source.fillModel,
    layout,
    renderTransaction,
    tableModel: source.tableModel,
    tableResizePreview,
  });
}

function createRendererFrameSource(
  layout: GridLayoutMetrics,
  source: GridFrameSource,
): RendererGridFrameSource<CellReadModel> {
  return {
    borderOverlayKeys: source.borderOverlayKeys,
    cellSourceProvider: createRendererCellSourceProvider(layout, source),
    clipboardModel: source.clipboardModel,
    fillModel: source.fillModel,
    headerSelection: source.headerSelection,
    refHighlightModel: source.refHighlightModel,
    tableModel: source.tableModel,
  };
}

function createRendererCellSourceProvider(
  layout: GridLayoutMetrics,
  source: GridFrameSource,
): CanvasCellSourceProvider<CellReadModel> {
  const {
    dateOrderPreference,
    decimalSeparator,
    functionLanguage,
    locale,
    thousandsSeparator,
  } = source.displaySettings;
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
    reader: source.cellReader,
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
