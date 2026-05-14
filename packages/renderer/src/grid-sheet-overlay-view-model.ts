import type { GridLayoutMetrics } from "@msheet/grid-layout";
import {
  createGridFilterHeaderButtonViewModels,
  type GridFilterHeaderButtonSource,
  type GridFilterHeaderButtonViewModel,
} from "./filter-header-overlay-view-model";
import {
  createGridTableTotalRowOverlayViewModel,
  type CreateGridTableTotalRowOverlayViewModelInput,
  type GridTableTotalRowOverlayTableSource,
  type GridTableTotalRowOverlayViewModel,
} from "./table-total-row-overlay-view-model";
import type { GridRenderTransaction } from "./transaction";

export interface GridSheetOverlayViewModel<
  TFilterTarget,
  TSort,
  TTable,
  TTotalFunction,
> {
  filterHeaderButtons: GridFilterHeaderButtonViewModel<TFilterTarget, TSort>[];
  tableTotalRowPicker: GridTableTotalRowOverlayViewModel<TTable, TTotalFunction> | null;
}

export interface CreateGridSheetOverlayViewModelInput<
  TFilterTarget,
  TSort,
  TTable extends GridTableTotalRowOverlayTableSource<TTotalFunction>,
  TTotalFunction,
> {
  filterHeaderSources?: readonly GridFilterHeaderButtonSource<TFilterTarget, TSort>[];
  layout: GridLayoutMetrics;
  renderTransaction: GridRenderTransaction;
  tableTotalRow?: Omit<
    CreateGridTableTotalRowOverlayViewModelInput<TTable, TTotalFunction>,
    "layout" | "renderTransaction"
  > | null;
}

export function createGridSheetOverlayViewModel<
  TFilterTarget,
  TSort,
  TTable extends GridTableTotalRowOverlayTableSource<TTotalFunction>,
  TTotalFunction,
>({
  filterHeaderSources = [],
  layout,
  renderTransaction,
  tableTotalRow = null,
}: CreateGridSheetOverlayViewModelInput<
  TFilterTarget,
  TSort,
  TTable,
  TTotalFunction
>): GridSheetOverlayViewModel<TFilterTarget, TSort, TTable, TTotalFunction> {
  return {
    filterHeaderButtons: createGridFilterHeaderButtonViewModels({
      layout,
      renderTransaction,
      sources: filterHeaderSources,
    }),
    tableTotalRowPicker: tableTotalRow
      ? createGridTableTotalRowOverlayViewModel({
          ...tableTotalRow,
          layout,
          renderTransaction,
        })
      : null,
  };
}
