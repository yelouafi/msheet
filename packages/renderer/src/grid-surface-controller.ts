import {
  createGridSurfaceInteractionAdapter,
  type GridSurfaceInteractionAdapter,
  type GridSurfaceInteractionAdapterInput,
} from "./grid-surface-interaction-adapter";

export type GridSurfaceController<TPointerEvent, TMouseEvent> =
  GridSurfaceInteractionAdapter<TPointerEvent, TMouseEvent>;

export type GridSurfaceControllerInput<TPointerEvent, TMouseEvent> =
  GridSurfaceInteractionAdapterInput<TPointerEvent, TMouseEvent>;

export function createGridSurfaceController<TPointerEvent, TMouseEvent>(
  input: GridSurfaceControllerInput<TPointerEvent, TMouseEvent>,
): GridSurfaceController<TPointerEvent, TMouseEvent> {
  return createGridSurfaceInteractionAdapter(input);
}
