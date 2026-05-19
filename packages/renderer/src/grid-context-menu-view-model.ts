import type { GridOverlayViewModelBase } from "./grid-sheet-overlay-view-model";

export interface GridContextMenuPlacementState<TContextMenuKind> {
  kind: TContextMenuKind;
  x: number;
  y: number;
}

export interface GridContextMenuAnchorPoint {
  x: number;
  y: number;
}

export interface GridContextMenuViewModel<TContextMenuKind, TContextMenuModel>
  extends GridOverlayViewModelBase<"grid-context-menu"> {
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
    id: `grid-context-menu:${String(state.kind)}`,
    kind: "grid-context-menu",
    model,
    state,
  };
}
