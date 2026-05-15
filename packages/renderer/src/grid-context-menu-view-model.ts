export const GRID_CONTEXT_MENU_WIDTH = 256;

const GRID_CONTEXT_MENU_VIEWPORT_PADDING = 8;
const DEFAULT_CONTEXT_MENU_HEIGHT = 240;

export interface GridContextMenuPlacementState<TContextMenuKind> {
  kind: TContextMenuKind;
  x: number;
  y: number;
}

export interface GridContextMenuViewportSize {
  height: number;
  width: number;
}

export interface GridContextMenuRootRect {
  left: number;
  top: number;
  width: number;
}

export interface GridContextMenuViewModel<TContextMenuKind, TContextMenuModel> {
  model: TContextMenuModel;
  rootRect: GridContextMenuRootRect;
  state: GridContextMenuPlacementState<TContextMenuKind>;
}

export interface CreateGridContextMenuViewModelInput<
  TContextMenuKind,
  TContextMenuModel,
> {
  menuHeight?: number;
  menuWidth?: number;
  model: TContextMenuModel | null;
  state: GridContextMenuPlacementState<TContextMenuKind> | null;
  viewportSize: GridContextMenuViewportSize;
}

export function createGridContextMenuViewModel<
  TContextMenuKind,
  TContextMenuModel,
>({
  menuHeight = DEFAULT_CONTEXT_MENU_HEIGHT,
  menuWidth = GRID_CONTEXT_MENU_WIDTH,
  model,
  state,
  viewportSize,
}: CreateGridContextMenuViewModelInput<
  TContextMenuKind,
  TContextMenuModel
>): GridContextMenuViewModel<TContextMenuKind, TContextMenuModel> | null {
  if (!model || !state) return null;

  return {
    model,
    rootRect: getGridContextMenuRootRect({
      menuHeight,
      menuWidth,
      viewportHeight: viewportSize.height,
      viewportWidth: viewportSize.width,
      x: state.x,
      y: state.y,
    }),
    state,
  };
}

function getGridContextMenuRootRect({
  menuHeight,
  menuWidth,
  viewportHeight,
  viewportWidth,
  x,
  y,
}: {
  menuHeight: number;
  menuWidth: number;
  viewportHeight: number;
  viewportWidth: number;
  x: number;
  y: number;
}): GridContextMenuRootRect {
  return {
    left: Math.min(
      viewportWidth - menuWidth - GRID_CONTEXT_MENU_VIEWPORT_PADDING,
      Math.max(GRID_CONTEXT_MENU_VIEWPORT_PADDING, x),
    ),
    top: Math.min(
      viewportHeight - menuHeight - GRID_CONTEXT_MENU_VIEWPORT_PADDING,
      Math.max(GRID_CONTEXT_MENU_VIEWPORT_PADDING, y),
    ),
    width: menuWidth,
  };
}
