import type {
  SpreadsheetTable,
  SpreadsheetTableTotalFunction,
} from "@msheet/core/types";
import type { GridLayoutMetrics } from "@msheet/grid-layout";
import {
  createGridFilterHeaderButtonViewModels,
  type GridFilterHeaderModel,
  type GridFilterHeaderTarget,
  type GridFilterHeaderButtonViewModel,
} from "./filter-header-overlay-view-model";
import type { GridFrameTableModel } from "./grid-frame-model";
import {
  createGridTableTotalRowOverlayViewModel,
  type GridTableTotalRowOverlayCommandModelFactory,
  type GridTableTotalRowOverlayViewModel,
} from "./table-total-row-overlay-view-model";
import type { GridRenderTransaction } from "./transaction";

export interface GridSheetOverlayViewModel<
  TFilterTarget extends GridFilterHeaderTarget,
  TSort,
  TFilterMenu = unknown,
> {
  filterHeaderButtons: GridFilterHeaderButtonViewModel<TFilterTarget, TSort>[];
  filterHeaderMenu: TFilterMenu | null;
  tableTotalRowPicker: GridTableTotalRowOverlayViewModel<
    SpreadsheetTable,
    SpreadsheetTableTotalFunction
  > | null;
}

export interface CreateGridSheetOverlayViewModelInput<
  TFilterTarget extends GridFilterHeaderTarget,
  TSort,
  TFilterMenu = unknown,
> {
  filterHeaderMenu?: TFilterMenu | null;
  filterHeaders?: readonly GridFilterHeaderModel<TFilterTarget, TSort>[];
  createTableTotalRowCommandModel?: GridTableTotalRowOverlayCommandModelFactory<
    SpreadsheetTableTotalFunction
  >;
  layout: GridLayoutMetrics;
  renderTransaction: GridRenderTransaction;
  tableModel: GridFrameTableModel;
}

export function createGridSheetOverlayViewModel<
  TFilterTarget extends GridFilterHeaderTarget,
  TSort,
  TFilterMenu = unknown,
>({
  createTableTotalRowCommandModel,
  filterHeaderMenu = null,
  filterHeaders = [],
  layout,
  renderTransaction,
  tableModel,
}: CreateGridSheetOverlayViewModelInput<
  TFilterTarget,
  TSort,
  TFilterMenu
>): GridSheetOverlayViewModel<TFilterTarget, TSort, TFilterMenu> {
  return {
    filterHeaderButtons: createGridFilterHeaderButtonViewModels({
      filterHeaders,
      layout,
      renderTransaction,
    }),
    filterHeaderMenu,
    tableTotalRowPicker: createGridTableTotalRowOverlayViewModel<
      SpreadsheetTable,
      SpreadsheetTableTotalFunction
    >({
      activeCell: tableModel.activeCell,
      activeSheetId: tableModel.activeSheetId,
      createCommandModel: createTableTotalRowCommandModel,
      defaultTotalFunction: "none",
      editingCell: tableModel.editingCell,
      layout,
      renderTransaction,
      tables: tableModel.tables,
    }),
  };
}
