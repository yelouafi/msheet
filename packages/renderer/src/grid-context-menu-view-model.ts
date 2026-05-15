export interface GridContextMenuPlacementState<TContextMenuKind> {
  kind: TContextMenuKind;
  x: number;
  y: number;
}

export interface GridContextMenuAnchorPoint {
  x: number;
  y: number;
}

export interface GridContextMenuViewModel<TContextMenuKind, TContextMenuModel> {
  anchorPoint: GridContextMenuAnchorPoint;
  model: TContextMenuModel;
  state: GridContextMenuPlacementState<TContextMenuKind>;
}

export interface CreateGridContextMenuViewModelInput<
  TContextMenuKind,
  TContextMenuModel,
> {
  model: TContextMenuModel | null;
  state: GridContextMenuPlacementState<TContextMenuKind> | null;
}

export function createGridContextMenuViewModel<
  TContextMenuKind,
  TContextMenuModel,
>({
  model,
  state,
}: CreateGridContextMenuViewModelInput<
  TContextMenuKind,
  TContextMenuModel
>): GridContextMenuViewModel<TContextMenuKind, TContextMenuModel> | null {
  if (!model || !state) return null;

  return {
    anchorPoint: {
      x: state.x,
      y: state.y,
    },
    model,
    state,
  };
}
