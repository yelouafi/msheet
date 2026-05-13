import {
  getCellLayoutRect,
  type GridLayoutMetrics,
  type LayoutRect,
} from "@msheet/grid-layout";
import { getGridOverlayViewportRect } from "./grid-hit-testing";
import {
  createSheetOverlayButtonModel,
  type SheetOverlayButtonModel,
} from "./overlay-commands";
import type { GridRenderTransaction } from "./transaction";

const TABLE_FILTER_BUTTON_BOTTOM_INSET = 1;
const TABLE_FILTER_BUTTON_RIGHT_INSET = 1;

export type GridFilterHeaderTargetKind = "range" | "table";

export interface GridFilterHeaderButtonSource<TTarget, TSort> {
  col: number;
  filtered: boolean;
  headerLabel: string;
  headerRow: number;
  sorted: boolean;
  sort?: TSort;
  target: TTarget;
  targetKey: string;
  targetKind: GridFilterHeaderTargetKind;
}

export interface GridFilterHeaderButtonViewModel<TTarget, TSort> {
  col: number;
  filtered: boolean;
  headerLabel: string;
  id: string;
  kind: "filter-header-button";
  rect: LayoutRect;
  sorted: boolean;
  sort?: TSort;
  target: TTarget;
  targetKey: string;
}

export interface CreateGridFilterHeaderButtonViewModelsInput<
  TTarget,
  TSort,
> {
  layout: GridLayoutMetrics;
  renderTransaction: GridRenderTransaction;
  sources: readonly GridFilterHeaderButtonSource<TTarget, TSort>[];
}

export function createGridFilterHeaderButtonViewModels<TTarget, TSort>({
  layout,
  renderTransaction,
  sources,
}: CreateGridFilterHeaderButtonViewModelsInput<
  TTarget,
  TSort
>): GridFilterHeaderButtonViewModel<TTarget, TSort>[] {
  const models: GridFilterHeaderButtonViewModel<TTarget, TSort>[] = [];

  for (const source of sources) {
    const anchorRect = getCellLayoutRect(layout, {
      row: source.headerRow,
      col: source.col,
    });
    const buttonModel = createFilterHeaderButtonModel({
      anchorRect,
      renderTransaction,
      targetKind: source.targetKind,
    });
    if (!buttonModel) continue;

    const rect = getOverlayHostLocalRect({
      model: buttonModel,
      renderTransaction,
    });
    if (!rect) continue;

    models.push({
      col: source.col,
      filtered: source.filtered,
      headerLabel: source.headerLabel,
      id: `filter-header-button:${source.targetKey}:${source.col}`,
      kind: "filter-header-button",
      rect,
      sorted: source.sorted,
      ...(source.sort !== undefined ? { sort: source.sort } : {}),
      target: source.target,
      targetKey: source.targetKey,
    });
  }

  return models;
}

function createFilterHeaderButtonModel({
  anchorRect,
  renderTransaction,
  targetKind,
}: {
  anchorRect: LayoutRect | null;
  renderTransaction: GridRenderTransaction;
  targetKind: GridFilterHeaderTargetKind;
}): SheetOverlayButtonModel | null {
  if (!anchorRect || anchorRect.width <= 0 || anchorRect.height <= 0) {
    return null;
  }

  const size = getFilterHeaderButtonSize(anchorRect.height);
  const tableButtonPlacement = targetKind === "table"
    ? getTableFilterHeaderButtonPlacement(anchorRect, size)
    : {};

  return createSheetOverlayButtonModel({
    anchorRect,
    buttonHeight: size,
    ...tableButtonPlacement,
    buttonWidth: size,
    renderTransaction,
  });
}

function getOverlayHostLocalRect({
  model,
  renderTransaction,
}: {
  model: SheetOverlayButtonModel;
  renderTransaction: GridRenderTransaction;
}): LayoutRect | null {
  const viewportRect = getGridOverlayViewportRect(renderTransaction, {
    ...model,
    rect: model.buttonRect,
  });
  if (!viewportRect) return null;

  return {
    ...viewportRect,
    left: viewportRect.left - renderTransaction.sheetSurfaceRect.left,
    top: viewportRect.top - renderTransaction.sheetSurfaceRect.top,
  };
}

function getFilterHeaderButtonSize(cellHeight: number): number {
  return Math.min(18, Math.max(16, cellHeight - 8));
}

function getTableFilterHeaderButtonPlacement(
  rect: LayoutRect,
  size: number,
) {
  return {
    buttonMinTopInset: Math.max(
      0,
      rect.height - size - TABLE_FILTER_BUTTON_BOTTOM_INSET,
    ),
    buttonRightInset: TABLE_FILTER_BUTTON_RIGHT_INSET,
  };
}
