import type { SpreadsheetTableTotalFunction } from "@msheet/core/types";
import type { GridLayoutMetrics } from "@msheet/grid-layout";
import {
  createGridFilterHeaderOverlayViewModel,
  type GridFilterHeaderOverlayViewModel,
  type GridFilterHeaderTarget,
} from "./filter-header-overlay-view-model";
import {
  createGridCellEditorOverlayViewModel,
  type GridCellEditorOverlayViewModel,
} from "./cell-editor-overlay-view-model";
import type { GridFrameTableModel } from "./grid-frame-model";
import type {
  GridRendererInputFilterHeaderOverlay,
  GridRendererInputSheetOverlays,
  GridRendererInputTableTotalRowOverlay,
} from "./grid-renderer-input";
import {
  createGridTableTotalRowOverlayViewModel,
  type GridTableTotalRowOverlayViewModel,
} from "./table-total-row-overlay-view-model";
import type { GridResizeOverlayViewModel } from "./grid-resize-overlay-view-model";
import {
  createGridSheetObjectOverlayViewModel,
  type GridSheetObjectOverlayViewModel,
} from "./sheet-object-overlay-view-model";
import type { GridRenderTransaction } from "./transaction";
import {
  createGridPivotTableOverlayViewModel,
  type GridPivotTableOverlayViewModel,
} from "./pivot-table-overlay-view-model";
import {
  createGridDataValidationDropdownOverlayViewModel,
  type GridDataValidationDropdownOverlayViewModel,
} from "./data-validation-dropdown-overlay-view-model";
import {
  createGridCheckboxOverlayViewModels,
  type GridCheckboxOverlayViewModel,
} from "./checkbox-overlay-view-model";
import {
  createGridOutlineControlsViewModel,
  type GridOutlineControlsViewModel,
} from "./outline-controls-view-model";
import type { GridReadTable } from "./grid-read-types";

export interface GridSheetOverlayViewModel<
  TFilterTarget extends GridFilterHeaderTarget,
  TSort,
  TFilterMenu = unknown,
> {
  cellEditor: GridCellEditorOverlayViewModel | null;
  checkboxes: readonly GridCheckboxOverlayViewModel[];
  dataValidationDropdown: GridDataValidationDropdownOverlayViewModel | null;
  filterHeader: GridFilterHeaderOverlayViewModel<
    TFilterTarget,
    TSort,
    TFilterMenu
  >;
  outlineControls: GridOutlineControlsViewModel;
  pivotTable: GridPivotTableOverlayViewModel;
  resizePreview: GridResizeOverlayViewModel | null;
  sheetObjects: GridSheetObjectOverlayViewModel;
  tableTotalRow: GridTableTotalRowOverlayViewModel<
    GridReadTable,
    SpreadsheetTableTotalFunction
  > | null;
}

export interface CreateGridSheetOverlayViewModelInput<
  TFilterTarget extends GridFilterHeaderTarget,
  TSort,
  TFilterMenu = unknown,
> {
  cellEditor?: GridRendererInputSheetOverlays<
    TFilterTarget,
    TSort,
    TFilterMenu
  >["cellEditor"];
  checkboxes?: GridRendererInputSheetOverlays<
    TFilterTarget,
    TSort,
    TFilterMenu
  >["checkboxes"];
  dataValidationDropdown?: GridRendererInputSheetOverlays<
    TFilterTarget,
    TSort,
    TFilterMenu
  >["dataValidationDropdown"];
  filterHeader: GridRendererInputFilterHeaderOverlay<
    TFilterTarget,
    TSort,
    TFilterMenu
  >;
  outlineControls?: GridRendererInputSheetOverlays<
    TFilterTarget,
    TSort,
    TFilterMenu
  >["outlineControls"];
  sheetObjects?: GridRendererInputSheetOverlays<
    TFilterTarget,
    TSort,
    TFilterMenu
  >["sheetObjects"];
  layout: GridLayoutMetrics;
  pivotTable?: GridRendererInputSheetOverlays<
    TFilterTarget,
    TSort,
    TFilterMenu
  >["pivotTable"];
  renderTransaction: GridRenderTransaction;
  tableTotalRow: GridRendererInputTableTotalRowOverlay;
  tableModel: GridFrameTableModel;
}

export function createGridSheetOverlayViewModel<
  TFilterTarget extends GridFilterHeaderTarget,
  TSort,
  TFilterMenu = unknown,
>({
  cellEditor = null,
  checkboxes = [],
  dataValidationDropdown = null,
  filterHeader,
  outlineControls,
  sheetObjects,
  layout,
  pivotTable,
  renderTransaction,
  tableTotalRow,
  tableModel,
}: CreateGridSheetOverlayViewModelInput<
  TFilterTarget,
  TSort,
  TFilterMenu
>): GridSheetOverlayViewModel<TFilterTarget, TSort, TFilterMenu> {
  return {
    cellEditor: createGridCellEditorOverlayViewModel({
      layout,
      renderTransaction,
      source: cellEditor,
    }),
    checkboxes: createGridCheckboxOverlayViewModels({
      layout,
      renderTransaction,
      sources: checkboxes ?? [],
    }),
    dataValidationDropdown: createGridDataValidationDropdownOverlayViewModel({
      layout,
      renderTransaction,
      source: dataValidationDropdown,
    }),
    filterHeader: createGridFilterHeaderOverlayViewModel({
      activeMenuSource: filterHeader.activeMenuSource ?? null,
      commands: filterHeader.commands,
      filterHeaders: filterHeader.headers,
      layout,
      menu: filterHeader.menu ?? null,
      renderTransaction,
    }),
    outlineControls: createGridOutlineControlsViewModel({
      layout,
      renderTransaction,
      source: outlineControls,
    }),
    pivotTable: createGridPivotTableOverlayViewModel({
      layout,
      renderTransaction,
      source: pivotTable,
    }),
    resizePreview: null,
    sheetObjects: createGridSheetObjectOverlayViewModel({
      layout,
      renderTransaction,
      source: sheetObjects,
    }),
    tableTotalRow: createGridTableTotalRowOverlayViewModel<
      GridReadTable,
      SpreadsheetTableTotalFunction
    >({
      activeCell: tableModel.activeCell,
      activeSheetId: tableModel.activeSheetId,
      createCommandModel: tableTotalRow.createCommandModel,
      defaultTotalFunction: "none",
      editingCell: tableModel.editingCell,
      layout,
      renderTransaction,
      tables: tableModel.tables,
    }),
  };
}
