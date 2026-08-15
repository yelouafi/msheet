import {
  createGridResizeSession,
  getGridResizeClientPos,
  updateGridResizeSession,
  type GridResizeAxis,
  type GridResizePreview,
  type GridResizeSession,
} from "./grid-resize-model";

export interface GridResizeDragMouseEvent {
  clientX: number;
  clientY: number;
  preventDefault?: () => void;
}

export interface GridResizeDragKeyboardEvent {
  key: string;
  preventDefault?: () => void;
}

export interface GridResizeCommitIntent {
  axis: GridResizeAxis;
  size: number;
  targetIndexes: number[];
}

export interface GridResizeDragActions {
  commitResize: (intent: GridResizeCommitIntent) => void;
  getResizeTargetIndexes: (axis: GridResizeAxis, index: number) => number[];
  setResizePreview: (preview: GridResizePreview | null) => void;
}

export interface GridResizeDragControllerInput {
  getActions: () => GridResizeDragActions;
}

export interface GridResizeDragController<
  TMouseEvent extends GridResizeDragMouseEvent,
  TKeyboardEvent extends GridResizeDragKeyboardEvent,
> {
  finishResizeDrag: (commit: boolean) => void;
  onWindowBlur: () => void;
  onWindowKeyDown: (event: TKeyboardEvent) => void;
  onWindowMouseMove: (event: TMouseEvent) => void;
  onWindowMouseUp: () => void;
  startResizeDrag: (
    axis: GridResizeAxis,
    index: number,
    startClientPos: number,
    startSize: number,
  ) => void;
}

export function createGridResizeDragController<
  TMouseEvent extends GridResizeDragMouseEvent,
  TKeyboardEvent extends GridResizeDragKeyboardEvent,
>({
  getActions,
}: GridResizeDragControllerInput): GridResizeDragController<TMouseEvent, TKeyboardEvent> {
  let session: GridResizeSession | null = null;

  const finishResizeDrag = (commit: boolean) => {
    if (!session) return;

    if (commit) {
      getActions().commitResize({
        axis: session.axis,
        size: session.currentSize,
        targetIndexes: [...session.targetIndexes],
      });
    }

    session = null;
    getActions().setResizePreview(null);
  };

  return {
    finishResizeDrag,
    onWindowBlur: () => {
      finishResizeDrag(false);
    },
    onWindowKeyDown: (event) => {
      if (!session || event.key !== "Escape") return;

      event.preventDefault?.();
      finishResizeDrag(false);
    },
    onWindowMouseMove: (event) => {
      if (!session) return;

      event.preventDefault?.();
      getActions().setResizePreview(updateGridResizeSession(
        session,
        getGridResizeClientPos(session.axis, event),
      ));
    },
    onWindowMouseUp: () => {
      finishResizeDrag(true);
    },
    startResizeDrag: (axis, index, startClientPos, startSize) => {
      const targetIndexes = getActions().getResizeTargetIndexes(axis, index);
      session = createGridResizeSession(
        axis,
        index,
        targetIndexes,
        startClientPos,
        startSize,
      );
      getActions().setResizePreview(updateGridResizeSession(session, startClientPos));
    },
  };
}
