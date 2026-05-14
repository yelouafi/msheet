import type {
  SpreadsheetTable,
  SpreadsheetTableTotalFunction,
} from "@msheet/core/types";
import type { GridLayoutMetrics } from "@msheet/grid-layout";
import {
  createGridFilterHeaderButtonViewModels,
  type GridFilterHeaderButtonSource,
  type GridFilterHeaderButtonViewModel,
} from "./filter-header-overlay-view-model";
import type { GridFrameTableModel } from "./grid-frame-model";
import {
  createGridTableTotalRowOverlayViewModel,
  type GridTableTotalRowOverlayViewModel,
} from "./table-total-row-overlay-view-model";
import type { GridRenderTransaction } from "./transaction";

export interface GridSheetOverlayViewModel<
  TFilterTarget,
  TSort,
> {
  filterHeaderButtons: GridFilterHeaderButtonViewModel<TFilterTarget, TSort>[];
  tableTotalRowPicker: GridTableTotalRowOverlayViewModel<
    SpreadsheetTable,
    SpreadsheetTableTotalFunction
  > | null;
}

export interface CreateGridSheetOverlayViewModelInput<
  TFilterTarget,
  TSort,
> {
  filterHeaderSources?: readonly GridFilterHeaderButtonSource<TFilterTarget, TSort>[];
  layout: GridLayoutMetrics;
  renderTransaction: GridRenderTransaction;
  tableModel: GridFrameTableModel;
}

export function createGridSheetOverlayViewModel<
  TFilterTarget,
  TSort,
>({
  filterHeaderSources = [],
  layout,
  renderTransaction,
  tableModel,
}: CreateGridSheetOverlayViewModelInput<
  TFilterTarget,
  TSort
>): GridSheetOverlayViewModel<TFilterTarget, TSort> {
  return {
    filterHeaderButtons: createGridFilterHeaderButtonViewModels({
      layout,
      renderTransaction,
      sources: filterHeaderSources,
    }),
    tableTotalRowPicker: createGridTableTotalRowOverlayViewModel<
      SpreadsheetTable,
      SpreadsheetTableTotalFunction
    >({
      activeCell: tableModel.activeCell,
      activeSheetId: tableModel.activeSheetId,
      defaultTotalFunction: "none",
      editingCell: tableModel.editingCell,
      layout,
      renderTransaction,
      tables: tableModel.tables,
    }),
  };
}
