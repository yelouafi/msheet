import type {
  SpreadsheetTable,
  SpreadsheetTableTotalFunction,
} from "@msheet/core/types";
import type { GridLayoutMetrics } from "@msheet/grid-layout";
import {
  createGridFilterHeaderOverlayViewModel,
  type GridFilterHeaderOverlayViewModel,
  type GridFilterHeaderTarget,
} from "./filter-header-overlay-view-model";
import type { GridFrameTableModel } from "./grid-frame-model";
import type {
  GridRendererInputFilterHeaderOverlay,
  GridRendererInputTableTotalRowOverlay,
} from "./grid-renderer-input";
import {
  createGridTableTotalRowOverlayViewModel,
  type GridTableTotalRowOverlayViewModel,
} from "./table-total-row-overlay-view-model";
import type { GridResizeOverlayViewModel } from "./grid-resize-overlay-view-model";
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
  resizePreview: GridResizeOverlayViewModel | null;
  tableTotalRow: GridTableTotalRowOverlayViewModel<
    SpreadsheetTable,
    SpreadsheetTableTotalFunction
  > | null;
}

export interface CreateGridSheetOverlayViewModelInput<
  TFilterTarget extends GridFilterHeaderTarget,
  TSort,
  TFilterMenu = unknown,
> {
  filterHeader: GridRendererInputFilterHeaderOverlay<
    TFilterTarget,
    TSort,
    TFilterMenu
  >;
  layout: GridLayoutMetrics;
  renderTransaction: GridRenderTransaction;
  tableTotalRow: GridRendererInputTableTotalRowOverlay;
  tableModel: GridFrameTableModel;
}

export function createGridSheetOverlayViewModel<
  TFilterTarget extends GridFilterHeaderTarget,
  TSort,
  TFilterMenu = unknown,
>({
  filterHeader,
  layout,
  renderTransaction,
  tableTotalRow,
  tableModel,
}: CreateGridSheetOverlayViewModelInput<
  TFilterTarget,
  TSort,
  TFilterMenu
>): GridSheetOverlayViewModel<TFilterTarget, TSort, TFilterMenu> {
  return {
    filterHeader: createGridFilterHeaderOverlayViewModel({
      activeMenuSource: filterHeader.activeMenuSource ?? null,
      commands: filterHeader.commands,
      filterHeaders: filterHeader.headers,
      layout,
      menu: filterHeader.menu ?? null,
      renderTransaction,
    }),
    resizePreview: null,
    tableTotalRow: createGridTableTotalRowOverlayViewModel<
      SpreadsheetTable,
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
