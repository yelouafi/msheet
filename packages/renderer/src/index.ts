import type { RectBounds } from "@msheet/core/bounds";
import type { CellWrapStyle } from "@msheet/core/types";
import type { GridLayoutMetrics } from "@msheet/grid-layout";
import type { SpreadsheetInteractionController } from "@msheet/interaction";
import type {
  GridContextMenuKind,
  GridContextMenuModel,
  SpreadsheetSession,
} from "@msheet/session";
import {
  createGridRuntime as createRendererGridRuntime,
  type GridRuntimeOptions as RendererGridRuntimeOptions,
  type GridRuntimeSessionBinding as RendererGridRuntimeSessionBinding,
} from "./grid-runtime";
import {
  getCanvasOverflowTextClipRectForReader,
  type CanvasOverflowTextClipRectForReaderInput,
} from "./sheet-canvas-overflow-clip";
import type { GridFilterHeaderTarget } from "./filter-header-overlay-view-model";
import type { GridContextMenuViewModel } from "./grid-context-menu-view-model";
import type { GridRootHostModel } from "./grid-root-host";
import type { GridSheetOverlayViewModel } from "./grid-sheet-overlay-view-model";
import type { GridViewportCanvasModel } from "./grid-viewport-canvas";
import type { GridPageViewMode } from "./page-layout-view-model";
import type { GridSplitPanePreference } from "./split-pane-view-model";

export {
  createSpreadsheetPrintPreviewViewModel,
} from "./print-preview-view-model";
export {
  CONDITIONAL_FORMAT_ICON_VIEW_BOX_SIZE,
  getConditionalFormatIconPresentation,
  getConditionalFormatIconViewModel,
  type ConditionalFormatIconCirclePrimitive,
  type ConditionalFormatIconPolygonPrimitive,
  type ConditionalFormatIconPresentation,
  type ConditionalFormatIconPrimitive,
  type ConditionalFormatIconRoundedRectPrimitive,
  type ConditionalFormatIconViewModel,
} from "./conditional-format-icon";
export type {
  SpreadsheetPrintPreviewBorderViewModel,
  SpreadsheetPrintPreviewCellViewModel,
  SpreadsheetPrintPreviewColumnViewModel,
  SpreadsheetPrintPreviewContext,
  SpreadsheetPrintPreviewHeaderFooterItemViewModel,
  SpreadsheetPrintPreviewIconSetViewModel,
  SpreadsheetPrintPreviewPageViewModel,
  SpreadsheetPrintPreviewRowViewModel,
  SpreadsheetPrintPreviewSheetObjectViewModel,
  SpreadsheetPrintPreviewUnsupportedObjectKind,
  SpreadsheetPrintPreviewViewModel,
  SpreadsheetPrintPreviewWarningKind,
  SpreadsheetPrintPreviewWarningViewModel,
} from "./print-preview-view-model";

export {
  createGridPageLayoutViewModel,
  NORMAL_GRID_PAGE_LAYOUT_VIEW_MODEL,
  type CreateGridPageLayoutViewModelInput,
  type GridPageBreakKind,
  type GridPageBreakViewModel,
  type GridPageLayoutPageViewModel,
  type GridPageLayoutPrintAreaViewModel,
  type GridPageLayoutViewModel,
  type GridPageViewMode,
} from "./page-layout-view-model";

export interface GridRuntimeRendererModel<
  TFilterTarget extends GridFilterHeaderTarget = GridFilterHeaderTarget,
  TSort = unknown,
  TFilterMenu = unknown,
  TContextMenuKind = unknown,
  TContextMenuModel = unknown,
> {
  contextMenu: GridContextMenuViewModel<
    TContextMenuKind,
    TContextMenuModel
  > | null;
  gridRootHostModel: GridRootHostModel;
  sheetOverlayModel: GridSheetOverlayViewModel<
    TFilterTarget,
    TSort,
    TFilterMenu
  >;
  viewportCanvasModel: GridViewportCanvasModel;
}

export type GridRuntimeSheetOverlayModel<
  TFilterTarget extends GridFilterHeaderTarget = GridFilterHeaderTarget,
  TSort = unknown,
  TFilterMenu = unknown,
> = GridSheetOverlayViewModel<TFilterTarget, TSort, TFilterMenu>;

export type GridRuntimeGlobalEventTargetName = "document" | "window";
type GridRuntimeEventListener = (event: unknown) => void;
type GridRuntimeEventListenerOptions =
  | boolean
  | {
      capture?: boolean;
      passive?: boolean;
    };

interface GridRuntimeEventTarget {
  addEventListener: (
    type: string,
    listener: GridRuntimeEventListener,
    options?: GridRuntimeEventListenerOptions,
  ) => void;
  removeEventListener: (
    type: string,
    listener: GridRuntimeEventListener,
    options?: GridRuntimeEventListenerOptions,
  ) => void;
}

type GridRuntimeGlobalEventTargetProvider = (
  target: GridRuntimeGlobalEventTargetName,
) => GridRuntimeEventTarget | null;
type GridRuntimeRepaintCallback = () => void;
type GridRuntimeRepaintCancel = () => void;
type GridRuntimeRepaintScheduler = (
  callback: GridRuntimeRepaintCallback,
) => GridRuntimeRepaintCancel;
type GridRuntimeTimeoutCallback = () => void;
type GridRuntimeTimeoutCancel = () => void;
type GridRuntimeTimeoutScheduler = (
  callback: GridRuntimeTimeoutCallback,
  delayMs: number,
) => GridRuntimeTimeoutCancel;

interface GridRuntimeViewportSizeSnapshot {
  width: number;
  height: number;
}

export interface GridRuntimeOptions {
  createCanvasSurface?: () => unknown;
  getGlobalEventTarget?: GridRuntimeGlobalEventTargetProvider;
  getPixelRatio?: () => number;
  getViewportFallbackSize?: () => GridRuntimeViewportSizeSnapshot;
  scheduleInteractionRefresh?: GridRuntimeRepaintScheduler;
  scheduleScrollbarOverlayHide?: GridRuntimeTimeoutScheduler;
  scheduleRepaint?: GridRuntimeRepaintScheduler;
  scrollbarOverlayVisibleMs?: number;
  shouldHandleRootInteractionEvent?: (event: unknown) => boolean;
}

interface GridRuntimeMountInput<
  TRootElement,
  TCanvasElement,
  TOverlayHostElement,
> {
  canvasElement?: TCanvasElement | null;
  overlayHostElement?: TOverlayHostElement | null;
  rootElement?: TRootElement | null;
}

type GridRuntimeModelListener = () => void;

interface GridRuntimeInvalidationSource {
  subscribeRendererInvalidation: (
    listener: GridRuntimeModelListener,
  ) => () => void;
}

type GridRuntimeInteractionController = Pick<
  SpreadsheetInteractionController,
  | "focusEditor"
  | "focusGrid"
  | "handleGridKey"
  | "pointerDownOnCell"
  | "pointerMoveToCell"
  | "pointerUp"
>;

interface GridRuntimeContextMenuSession<
  TContextMenuKind = GridContextMenuKind,
  TContextMenuModel = GridContextMenuModel,
> {
  gridContextMenu: {
    getModel: (kind: TContextMenuKind) => TContextMenuModel;
  };
}

interface GridRuntimeSessionBinding<
  TContextMenuKind = GridContextMenuKind,
  TContextMenuModel = GridContextMenuModel,
> {
  contextMenu?: {
    session: GridRuntimeContextMenuSession<
      TContextMenuKind,
      TContextMenuModel
    >;
  };
  interaction: GridRuntimeInteractionController;
  invalidation: GridRuntimeInvalidationSource;
  session: SpreadsheetSession;
}

interface GridRuntimeSessionFrameInput {
  paintCacheKey?: unknown;
  pageViewMode?: GridPageViewMode;
  showFormulas?: boolean;
  showHeadings?: boolean;
  splitPane?: Partial<GridSplitPanePreference> | null;
  splitPaneSheetId?: string;
  zoom?: number;
}

export interface GridRuntime<
  TRootElement = unknown,
  TCanvasElement = unknown,
  TOverlayHostElement = unknown,
> {
  attachCanvasElement: (element: TCanvasElement | null) => void;
  attachOverlayCanvasElement: (element: TCanvasElement | null) => void;
  attachRootElement: (element: TRootElement | null) => void;
  closeContextMenu: () => boolean;
  dispose: () => void;
  getRendererModel: () => GridRuntimeRendererModel | null;
  getSheetOverlayModel: () => GridRuntimeSheetOverlayModel | null;
  mount: (
    input?: GridRuntimeMountInput<
      TRootElement,
      TCanvasElement,
      TOverlayHostElement
    >,
  ) => void;
  subscribeRendererModel: (
    listener: GridRuntimeModelListener,
  ) => () => void;
  subscribeSheetOverlayModel: (
    listener: GridRuntimeModelListener,
  ) => () => void;
  bindSessionRuntime: (input: GridRuntimeSessionBinding) => void;
  refreshViewportSize: () => boolean;
  updateSessionFrame: <
    TFilterTarget extends GridFilterHeaderTarget = GridFilterHeaderTarget,
    TSort = unknown,
    TFilterMenu = unknown,
    TContextMenuKind = GridContextMenuKind,
    TContextMenuModel = GridContextMenuModel,
  >(
    input?: GridRuntimeSessionFrameInput,
  ) => GridRuntimeRendererModel<
    TFilterTarget,
    TSort,
    TFilterMenu,
    TContextMenuKind,
    TContextMenuModel
  >;
}

export function createGridRuntime<
  TRootElement = unknown,
  TCanvasElement = unknown,
  TOverlayHostElement = unknown,
>(
  options: GridRuntimeOptions = {},
): GridRuntime<
  TRootElement,
  TCanvasElement,
  TOverlayHostElement
> {
  const runtime = createRendererGridRuntime<
    TRootElement,
    any,
    TOverlayHostElement,
    any,
    any,
    any,
    any,
    any,
    any,
    any
  >(options as RendererGridRuntimeOptions);

  return {
    attachCanvasElement: (element) => runtime.attachCanvasElement(element as any),
    attachOverlayCanvasElement: (element) =>
      runtime.attachOverlayCanvasElement(element as any),
    attachRootElement: runtime.attachRootElement,
    closeContextMenu: runtime.closeContextMenu,
    dispose: runtime.dispose,
    getRendererModel: runtime.getRendererModel,
    getSheetOverlayModel: runtime.getSheetOverlayModel,
    mount: (input) => runtime.mount(input as any),
    refreshViewportSize: runtime.refreshViewportSize,
    subscribeRendererModel: runtime.subscribeRendererModel,
    subscribeSheetOverlayModel: runtime.subscribeSheetOverlayModel,
    bindSessionRuntime: (input) => {
      runtime.bindSessionRuntime(
        input as RendererGridRuntimeSessionBinding<any, any, any, any>,
      );
    },
    updateSessionFrame: (input) =>
      runtime.updateSessionFrame(input as any) as any,
  };
}

export interface GridOverflowTextClipRect {
  left: number;
  width: number;
}

export type GridOverflowTextAlign = "left" | "center" | "right";

export interface GridOverflowTextClipRectForReaderInput<TReadModel> {
  bounds: RectBounds;
  layout: GridLayoutMetrics;
  rect: GridOverflowTextClipRect;
  resolveCellBackgroundColor: (model: TReadModel) => string | null;
  resolveCellDataBar?: (model: TReadModel) => unknown;
  resolveCellDisplayText: (model: TReadModel) => string;
  resolveCellIsBlank: (model: TReadModel) => boolean;
  resolveCellIsMerged: (model: TReadModel) => boolean;
  resolveCellReadModel: (row: number, col: number) => TReadModel;
  textAlign: GridOverflowTextAlign;
  wrapStyle: CellWrapStyle;
}

export function getGridOverflowTextClipRectForReader<TReadModel>(
  input: GridOverflowTextClipRectForReaderInput<TReadModel>,
): GridOverflowTextClipRect {
  return getCanvasOverflowTextClipRectForReader(
    input as CanvasOverflowTextClipRectForReaderInput<TReadModel>,
  );
}

export {
  type GridInteractionLayerHostModel,
  type GridRootElementHostModel,
} from "./grid-root-host";

export {
  type GridViewportCanvasModel,
} from "./grid-viewport-canvas";

export {
  createGridSplitPaneViewModel,
  getGridSplitPaneAtPoint,
  hitTestGridSplitPaneBar,
  resolveGridSplitPaneDragRatio,
  type GridSplitPaneAxis,
  type GridSplitPaneBarViewModel,
  type GridSplitPaneId,
  type GridSplitPanePreference,
  type GridSplitPaneScrollPosition,
  type GridSplitPaneScrollPositions,
  type GridSplitPaneViewModel,
  type GridSplitPaneViewportViewModel,
} from "./split-pane-view-model";

export {
  type GridCellEditorOverlayViewModel,
  type GridCellEditorTextStyle,
  getGridCellEditorVerticalInsets,
} from "./cell-editor-overlay-view-model";

export {
  type GridDataValidationDropdownOverlayViewModel,
} from "./data-validation-dropdown-overlay-view-model";

export {
  type GridCheckboxOverlayViewModel,
} from "./checkbox-overlay-view-model";

export {
  createGridHorizontalBarDataLabelPlacement,
  createGridPointDataLabelPlacement,
  createGridVerticalBarDataLabelPlacement,
  isGridBarDataLabelInsidePosition,
  isGridPointDataLabelInsidePosition,
  type GridChartDataLabelPlacementViewModel,
  type GridChartDataLabelPosition,
} from "./chart-data-label-placement-view-model";

export {
  type GridContextMenuAnchorPoint,
  type GridContextMenuViewModel,
} from "./grid-context-menu-view-model";

export {
  type GridFilterHeaderButtonViewModel,
  type GridFilterHeaderMenuAnchorViewModel,
} from "./filter-header-overlay-view-model";

export {
  type GridResizeOverlayViewModel,
} from "./grid-resize-overlay-view-model";

export {
  createGridOutlineControlsViewModel,
  GRID_OUTLINE_TRACK_SIZE,
  type GridOutlineBracketViewModel,
  type GridOutlineCommand,
  type GridOutlineControlViewModel,
  type GridOutlineControlsViewModel,
  type GridOutlineGroupCollapseCommand,
  type GridOutlineLevelControlViewModel,
  type GridOutlineSetLevelCommand,
} from "./outline-controls-view-model";

export {
  createGridPivotTableOverlayViewModel,
  type GridPivotTableCellViewModel,
  type GridPivotTableFieldHeaderAnchorViewModel,
  type GridPivotTableFilterAnchorViewModel,
  type GridPivotTableMemberExpansionAnchorViewModel,
  type GridPivotTableOutlineFrameViewModel,
  type GridPivotTableOutlineSide,
  type GridPivotTableOverlayViewModel,
} from "./pivot-table-overlay-view-model";

export {
  createGridSheetObjectAnchorFromSheetRect,
  type GridSheetObjectCommandModel,
  type GridSheetObjectOverlayViewModel,
  type GridSheetObjectViewModel,
} from "./sheet-object-overlay-view-model";

export {
  withGridSuggestedSheetObjectPlacement,
} from "./sheet-object-placement-view-model";

export {
  createGridRendererLayoutFromSession,
} from "./grid-renderer-session";

export {
  resolveGridSheetObjectDragPreviewRect,
  resolveGridSheetObjectResizeRect,
  type GridSheetObjectDragPreview,
  type GridSheetObjectResizeHandle,
} from "./sheet-object-drag-view-model";

export {
  type GridTableTotalRowOverlayViewModel,
} from "./table-total-row-overlay-view-model";

export type { GridReadTable } from "./grid-read-types";
export { createWorkbookGridWindow, createWorkbookGridWindowInput, type WorkbookGridWindowOptions } from "./workbook-grid-window";
export { buildWorkbookCanvasCells, createWorkbookCanvasCellSource, type WorkbookCanvasCellSourceOptions } from "./workbook-canvas-cell-source";
export { createWorkbookCheckboxOverlays, type WorkbookCheckboxOverlayViewModel } from "./workbook-checkbox-overlay";
export { createWorkbookGridFrame, hitTestWorkbookGridCell, hitTestWorkbookGridHeader } from "./workbook-grid-frame";
export { createGridViewportCanvasModel, createGridViewportCanvasSurfaceController } from "./grid-viewport-canvas";
export { createMeasuredGridCellEditorViewModel } from "./measured-cell-editor-view-model";
export { createWorkbookGridViewport } from "./workbook-grid-viewport";
export { createWorkbookHeaderResize, getWorkbookHeaderResizeCursor } from "./workbook-header-resize";
export type { WorkbookTableTotalOverlayViewModel } from "./workbook-table-total-overlay";
export type { WorkbookTableFilterOverlayViewModel } from "./workbook-table-filter-overlay";

export {createWorkbookTableResize, hitTestWorkbookTableResize} from "./workbook-table-resize";
export type {WorkbookValidationControlOverlayViewModel} from "./workbook-validation-control-overlay";

export type {WorkbookChartOverlayViewModel} from "./workbook-chart-overlay";

export {createWorkbookChartInsertionViewModel} from "./workbook-chart-insertion";
export {resolveWorkbookChartDrag} from "./workbook-chart-drag";

export type {WorkbookSlicerOverlayViewModel} from "./workbook-slicer-overlay";

export {resolveWorkbookSlicerDrag} from "./workbook-slicer-drag";

export {createWorkbookSlicerInsertionViewModel} from "./workbook-slicer-insertion";

export type {WorkbookImageOverlayViewModel} from "./workbook-image-overlay";
export {resolveWorkbookImageDrag} from "./workbook-image-drag";

export {createWorkbookAutofill, hitTestWorkbookAutofill, type WorkbookAutofillPreview} from "./workbook-autofill";

export {createWorkbookOutlineOverlay, type WorkbookOutlineOverlayViewModel} from "./workbook-outline-overlay";
export {getWorkbookContextMenuTarget, getWorkbookContextMenuPlacement} from "./workbook-context-menu";

export {createWorkbookGridView, type WorkbookGridView, type WorkbookGridViewSettings} from "./workbook-grid-view";

export {createWorkbookPivotMemberOverlays, type WorkbookPivotMemberOverlayViewModel} from "./workbook-pivot-member-overlay";
export {createWorkbookPivotFieldOverlays, type WorkbookPivotFieldOverlayViewModel} from "./workbook-pivot-field-overlay";

export type {WorkbookPivotReportFilterOverlayViewModel} from "./workbook-pivot-report-filter-overlay";

export {createWorkbookRowHeightResolver, type WorkbookRowHeightMeasurementHost, type WorkbookTextMeasurementViewModel} from "./workbook-row-height-resolver";

export {createWorkbookHeaderAutoFitResolver} from "./workbook-header-auto-fit";

export {getWorkbookHeaderResizeTarget} from "./workbook-header-resize";

export {hitTestWorkbookTableSelection} from "./workbook-table-selection";
