import type {
  SpreadsheetTable,
  SpreadsheetTableTotalFunction,
} from "@msheet/core/types";
import type { GridLayoutMetrics } from "@msheet/grid-layout";
import {
  createDefaultGridFilterHeaderMenuCommandModel,
  createGridFilterHeaderOverlayViewModel,
  type GridFilterHeaderOverlayViewModel,
  type GridFilterHeaderMenuCommandModel,
  type GridFilterHeaderModel,
  type GridFilterHeaderMenuSource,
  type GridFilterHeaderTarget,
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
  filterHeader: GridFilterHeaderOverlayViewModel<
    TFilterTarget,
    TSort,
    TFilterMenu
  >;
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
  activeFilterHeaderMenuSource?:
    | GridFilterHeaderMenuSource<TFilterTarget>
    | null;
  filterHeaderMenuCommands?: GridFilterHeaderMenuCommandModel;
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
  activeFilterHeaderMenuSource = null,
  createTableTotalRowCommandModel,
  filterHeaderMenu = null,
  filterHeaderMenuCommands =
    createDefaultGridFilterHeaderMenuCommandModel(),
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
    filterHeader: createGridFilterHeaderOverlayViewModel({
      activeMenuSource: activeFilterHeaderMenuSource,
      commands: filterHeaderMenuCommands,
      filterHeaders,
      layout,
      menu: filterHeaderMenu,
      renderTransaction,
    }),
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
