import type { RectBounds } from "@msheet/core/bounds";
import {
  getCellLayoutRect,
  type GridLayoutMetrics,
  type LayoutRect,
} from "@msheet/grid-layout";
import {
  createSheetOverlayButtonModel,
  type SheetOverlayButtonModel,
} from "./overlay-commands";
import { getSheetOverlayHostLocalRect } from "./sheet-overlay-view-model";
import type { GridOverlayViewModelBase } from "./grid-sheet-overlay-view-model";
import type { GridRenderTransaction } from "./transaction";

const TABLE_FILTER_BUTTON_BOTTOM_INSET = 1;
const TABLE_FILTER_BUTTON_RIGHT_INSET = 1;
const FILTER_HEADER_MENU_ANCHOR_GAP = 4;

export type GridFilterHeaderTargetKind = "range" | "table";

export type GridFilterHeaderTarget =
  | {
      kind: "range";
      sheetId: string;
    }
  | {
      kind: "table";
      sheetId: string;
      tableId: string;
    };

export interface GridFilterHeaderMenuSource<
  TTarget extends GridFilterHeaderTarget = GridFilterHeaderTarget,
> {
  col: number;
  target: TTarget;
}

export interface GridFilterHeaderColumnModel<TSort = unknown> {
  col: number;
  filtered: boolean;
  headerLabel: string;
  sorted: boolean;
  sort?: TSort;
}

export interface GridFilterHeaderModel<
  TTarget extends GridFilterHeaderTarget = GridFilterHeaderTarget,
  TSort = unknown,
> {
  bounds: RectBounds;
  columns: readonly GridFilterHeaderColumnModel<TSort>[];
  target: TTarget;
}

export interface GridFilterHeaderButtonViewModel<
  TTarget extends GridFilterHeaderTarget = GridFilterHeaderTarget,
  TSort = unknown,
> extends GridOverlayViewModelBase<"filter-header-button"> {
  col: number;
  filtered: boolean;
  headerLabel: string;
  rect: LayoutRect;
  sorted: boolean;
  sort?: TSort;
  target: TTarget;
  targetKey: string;
}

export interface GridFilterHeaderMenuAnchorViewModel<
  TTarget extends GridFilterHeaderTarget = GridFilterHeaderTarget,
  TSort = unknown,
> extends GridOverlayViewModelBase<"filter-header-menu-anchor"> {
  button: GridFilterHeaderButtonViewModel<TTarget, TSort>;
  position: {
    left: number;
    top: number;
  };
  rect: LayoutRect;
}

export interface GridFilterHeaderMenuCommandModel {
  closeMenu: () => void;
  dispatchCommand: (command: unknown) => boolean;
  openMenuForButton: (
    button: GridFilterHeaderButtonViewModel,
  ) => void;
  toggleMenuForButton: (
    button: GridFilterHeaderButtonViewModel,
  ) => void;
}

export interface GridFilterHeaderOverlayViewModel<
  TTarget extends GridFilterHeaderTarget = GridFilterHeaderTarget,
  TSort = unknown,
  TFilterMenu = unknown,
> extends GridOverlayViewModelBase<"filter-header-overlay"> {
  activeMenuAnchor: GridFilterHeaderMenuAnchorViewModel<TTarget, TSort> | null;
  buttons: GridFilterHeaderButtonViewModel<TTarget, TSort>[];
  commands: GridFilterHeaderMenuCommandModel;
  menu: TFilterMenu | null;
}

export interface CreateGridFilterHeaderButtonViewModelsInput<
  TTarget extends GridFilterHeaderTarget,
  TSort,
> {
  filterHeaders: readonly GridFilterHeaderModel<TTarget, TSort>[];
  layout: GridLayoutMetrics;
  renderTransaction: GridRenderTransaction;
}

export interface CreateGridFilterHeaderOverlayViewModelInput<
  TTarget extends GridFilterHeaderTarget,
  TSort,
  TFilterMenu = unknown,
> {
  activeMenuSource?: GridFilterHeaderMenuSource<TTarget> | null;
  commands?: GridFilterHeaderMenuCommandModel;
  filterHeaders?: readonly GridFilterHeaderModel<TTarget, TSort>[];
  layout: GridLayoutMetrics;
  menu?: TFilterMenu | null;
  renderTransaction: GridRenderTransaction;
}

export function createGridFilterHeaderOverlayViewModel<
  TTarget extends GridFilterHeaderTarget,
  TSort,
  TFilterMenu = unknown,
>({
  activeMenuSource = null,
  commands = createDefaultGridFilterHeaderMenuCommandModel(),
  filterHeaders = [],
  layout,
  menu = null,
  renderTransaction,
}: CreateGridFilterHeaderOverlayViewModelInput<
  TTarget,
  TSort,
  TFilterMenu
>): GridFilterHeaderOverlayViewModel<TTarget, TSort, TFilterMenu> {
  const buttons = createGridFilterHeaderButtonViewModels({
    filterHeaders,
    layout,
    renderTransaction,
  });
  const activeButton = findFilterHeaderButtonForSource({
    buttons,
    source: activeMenuSource,
  });

  return {
    activeMenuAnchor: activeButton
      ? createGridFilterHeaderMenuAnchorViewModel(activeButton)
      : null,
    buttons,
    commands,
    id: "filter-header-overlay",
    kind: "filter-header-overlay",
    menu,
  };
}

export function createGridFilterHeaderButtonViewModels<
  TTarget extends GridFilterHeaderTarget,
  TSort,
>({
  filterHeaders,
  layout,
  renderTransaction,
}: CreateGridFilterHeaderButtonViewModelsInput<
  TTarget,
  TSort
>): GridFilterHeaderButtonViewModel<TTarget, TSort>[] {
  const models: GridFilterHeaderButtonViewModel<TTarget, TSort>[] = [];

  for (const filterHeader of filterHeaders) {
    const targetKey = getGridFilterHeaderTargetKey(filterHeader.target);

    for (const column of filterHeader.columns) {
      const anchorRect = getCellLayoutRect(layout, {
        row: filterHeader.bounds.topLeft.row,
        col: column.col,
      });
      const buttonModel = createFilterHeaderButtonModel({
        anchorRect,
        renderTransaction,
        targetKind: filterHeader.target.kind,
      });
      if (!buttonModel) continue;

      const rect = getOverlayHostLocalRect({
        model: buttonModel,
        renderTransaction,
      });
      if (!rect) continue;

      models.push({
        col: column.col,
        filtered: column.filtered,
        headerLabel: column.headerLabel,
        id: `filter-header-button:${targetKey}:${column.col}`,
        kind: "filter-header-button",
        rect,
        sorted: column.sorted,
        ...(column.sort !== undefined ? { sort: column.sort } : {}),
        target: filterHeader.target,
        targetKey,
      });
    }
  }

  return models;
}

export function getGridFilterHeaderTargetKey(
  target: GridFilterHeaderTarget,
): string {
  return target.kind === "range"
    ? `range:${target.sheetId}`
    : `table:${target.sheetId}:${target.tableId}`;
}

export function createGridFilterHeaderMenuAnchorViewModel<
  TTarget extends GridFilterHeaderTarget,
  TSort,
>(
  button: GridFilterHeaderButtonViewModel<TTarget, TSort>,
): GridFilterHeaderMenuAnchorViewModel<TTarget, TSort> {
  return {
    button,
    id: `filter-header-menu-anchor:${button.targetKey}:${button.col}`,
    kind: "filter-header-menu-anchor",
    position: {
      left: button.rect.left,
      top: button.rect.top + button.rect.height + FILTER_HEADER_MENU_ANCHOR_GAP,
    },
    rect: button.rect,
  };
}

export function createDefaultGridFilterHeaderMenuCommandModel(): GridFilterHeaderMenuCommandModel {
  return {
    closeMenu: () => undefined,
    dispatchCommand: () => false,
    openMenuForButton: () => undefined,
    toggleMenuForButton: () => undefined,
  };
}

function findFilterHeaderButtonForSource<
  TTarget extends GridFilterHeaderTarget,
  TSort,
>({
  buttons,
  source,
}: {
  buttons: readonly GridFilterHeaderButtonViewModel<TTarget, TSort>[];
  source: GridFilterHeaderMenuSource<TTarget> | null;
}): GridFilterHeaderButtonViewModel<TTarget, TSort> | null {
  if (!source) return null;

  const targetKey = getGridFilterHeaderTargetKey(source.target);
  return buttons.find((button) =>
    button.col === source.col && button.targetKey === targetKey
  ) ?? null;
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
  return getSheetOverlayHostLocalRect(renderTransaction, {
    ...model,
    rect: model.buttonRect,
  });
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
