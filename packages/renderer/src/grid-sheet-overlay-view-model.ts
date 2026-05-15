import type {
  SpreadsheetTable,
  SpreadsheetTableTotalFunction,
} from "@msheet/core/types";
import type { GridLayoutMetrics } from "@msheet/grid-layout";
import {
  createDefaultGridFilterHeaderMenuCommandModel,
  createGridFilterHeaderButtonViewModels,
  createGridFilterHeaderMenuAnchorViewModel,
  getGridFilterHeaderTargetKey,
  type GridFilterHeaderMenuCommandModel,
  type GridFilterHeaderModel,
  type GridFilterHeaderMenuAnchorViewModel,
  type GridFilterHeaderMenuSource,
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
  activeFilterHeaderButton: GridFilterHeaderButtonViewModel<
    TFilterTarget,
    TSort
  > | null;
  activeFilterHeaderMenuAnchor: GridFilterHeaderMenuAnchorViewModel<
    TFilterTarget,
    TSort
  > | null;
  filterHeaderButtons: GridFilterHeaderButtonViewModel<TFilterTarget, TSort>[];
  filterHeaderMenuCommands: GridFilterHeaderMenuCommandModel;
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
  const filterHeaderButtons = createGridFilterHeaderButtonViewModels({
    filterHeaders,
    layout,
    renderTransaction,
  });
  const activeFilterHeaderButton = findActiveFilterHeaderButton({
    buttons: filterHeaderButtons,
    source: activeFilterHeaderMenuSource,
  });

  return {
    activeFilterHeaderButton,
    activeFilterHeaderMenuAnchor: activeFilterHeaderButton
      ? createGridFilterHeaderMenuAnchorViewModel(activeFilterHeaderButton)
      : null,
    filterHeaderButtons,
    filterHeaderMenuCommands,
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

function findActiveFilterHeaderButton<
  TFilterTarget extends GridFilterHeaderTarget,
  TSort,
>({
  buttons,
  source,
}: {
  buttons: readonly GridFilterHeaderButtonViewModel<TFilterTarget, TSort>[];
  source: GridFilterHeaderMenuSource<TFilterTarget> | null;
}): GridFilterHeaderButtonViewModel<TFilterTarget, TSort> | null {
  if (!source) return null;

  const targetKey = getGridFilterHeaderTargetKey(source.target);
  return buttons.find((button) =>
    button.col === source.col && button.targetKey === targetKey
  ) ?? null;
}
