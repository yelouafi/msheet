import type { RectBounds } from "@msheet/core/bounds";
import type { CellWrapStyle } from "@msheet/core/types";
import type { GridLayoutMetrics } from "@msheet/grid-layout";
import {
  getCanvasOverflowTextClipRectForReader,
  type CanvasOverflowTextClipRectForReaderInput,
} from "./sheet-canvas-overflow-clip";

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
  type GridSheetObjectOverlayViewModel,
  type GridSheetObjectViewModel,
} from "./sheet-object-overlay-view-model";

export {
  withGridSuggestedSheetObjectPlacement,
} from "./sheet-object-placement-view-model";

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
