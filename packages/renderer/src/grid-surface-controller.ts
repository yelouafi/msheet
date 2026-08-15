import {
  createGridSurfaceInteractionAdapter,
  type GridSurfaceInteractionAdapter,
  type GridSurfaceInteractionAdapterInput,
} from "./grid-surface-interaction-adapter";

export type GridSurfaceController<
  TPointerEvent,
  TMouseEvent,
  TWindowPointerEvent = TPointerEvent,
> = GridSurfaceInteractionAdapter<TPointerEvent, TMouseEvent, TWindowPointerEvent>;

export type GridSurfaceControllerInput<
  TPointerEvent,
  TMouseEvent,
  TWindowPointerEvent = TPointerEvent,
> = GridSurfaceInteractionAdapterInput<TPointerEvent, TMouseEvent, TWindowPointerEvent>;

export function createGridSurfaceController<
  TPointerEvent,
  TMouseEvent,
  TWindowPointerEvent = TPointerEvent,
>(
  input: GridSurfaceControllerInput<TPointerEvent, TMouseEvent, TWindowPointerEvent>,
): GridSurfaceController<TPointerEvent, TMouseEvent, TWindowPointerEvent> {
  return createGridSurfaceInteractionAdapter(input);
}
