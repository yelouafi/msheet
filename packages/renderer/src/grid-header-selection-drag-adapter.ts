import {
  createGridDragLifecycleSession,
  type GridDragLifecycleSession,
} from "./grid-drag-lifecycle";
import {
  createGridHeaderSelectionDragController,
  type GridHeaderSelectionDragAxis,
  type GridHeaderSelectionDragIntent,
  type GridHeaderSelectionDragModel,
  type GridHeaderSelectionDragTarget,
} from "./header-selection-drag";
import type { GridSurfaceInteractionResolver } from "./grid-surface-interaction-resolver";

export interface GridHeaderSelectionDragWindowMouseEvent {
  buttons: number;
  clientX: number;
  clientY: number;
}

export interface GridHeaderSelectionDragAdapterInput {
  getInteractionResolver: () => GridSurfaceInteractionResolver;
  onIntent: (intent: GridHeaderSelectionDragIntent) => void;
}

export interface GridHeaderSelectionDragAdapter {
  clear: () => void;
  onWindowBlur: () => void;
  onWindowMouseMove: (event: GridHeaderSelectionDragWindowMouseEvent) => void;
  onWindowMouseUp: () => void;
  start: (axis: GridHeaderSelectionDragAxis) => void;
}

type HeaderSelectionDragLifecycleSession = GridDragLifecycleSession<
  GridHeaderSelectionDragModel,
  GridHeaderSelectionDragTarget,
  null,
  null
>;

export function createGridHeaderSelectionDragAdapter({
  getInteractionResolver,
  onIntent,
}: GridHeaderSelectionDragAdapterInput): GridHeaderSelectionDragAdapter {
  const session: HeaderSelectionDragLifecycleSession = createGridDragLifecycleSession();

  const clear = () => {
    session.clear();
  };

  return {
    clear,
    onWindowBlur: clear,
    onWindowMouseMove: (event) => {
      const model = session.getSnapshot().model;
      if (!model) return;

      if ((event.buttons & 1) !== 1) {
        clear();
        return;
      }

      const target = getGridHeaderSelectionDragTarget({
        axis: model.axis,
        clientX: event.clientX,
        clientY: event.clientY,
        interactionResolver: getInteractionResolver(),
      });
      const snapshot = session.update(target);
      const intent = snapshot?.model?.intent ?? null;
      if (intent) {
        onIntent(intent);
      }
    },
    onWindowMouseUp: clear,
    start: (axis) => {
      session.start(createGridHeaderSelectionDragController({ axis }));
    },
  };
}

export function getGridHeaderSelectionDragTarget({
  axis,
  clientX,
  clientY,
  interactionResolver,
}: {
  axis: GridHeaderSelectionDragAxis;
  clientX: number;
  clientY: number;
  interactionResolver: GridSurfaceInteractionResolver;
}): GridHeaderSelectionDragTarget | null {
  if (axis === "column") {
    const col = interactionResolver.getColumnHeaderFromPoint(clientX, true);
    return col === null ? null : { axis: "column", col };
  }

  const row = interactionResolver.getRowHeaderFromPoint(clientY, true);
  return row === null ? null : { axis: "row", row };
}
