import type { CellCoord } from "@msheet/core/types";
import {
  createAutofillDragController,
  type AutofillDragCommitIntent,
  type AutofillDragModel,
  type AutofillPreviewResolver,
} from "./autofill-drag";
import {
  createGridDragLifecycleSession,
  type GridDragLifecycleSession,
} from "./grid-drag-lifecycle";
import type { GridCellPointResolver } from "./grid-surface-interaction-resolver";

export interface GridAutofillDragPointerEvent {
  clientX: number;
  clientY: number;
  pointerId: number;
}

export interface GridAutofillDragKeyboardEvent {
  key: string;
}

export interface GridAutofillDragActions<TPreview> {
  canStartAutofillDrag: () => boolean;
  commitAutofill: (target: CellCoord) => void;
  focusGrid: () => void;
  resolvePreview: AutofillPreviewResolver<TPreview>;
  setFillPreview: (preview: TPreview | null) => void;
}

export interface GridAutofillDragControllerInput<TPreview> {
  getActions: () => GridAutofillDragActions<TPreview>;
  getCellFromPoint: () => GridCellPointResolver;
}

export interface GridAutofillDragController<
  TPointerEvent extends GridAutofillDragPointerEvent,
  TKeyboardEvent extends GridAutofillDragKeyboardEvent,
> {
  onWindowBlur: () => void;
  onWindowKeyDown: (event: TKeyboardEvent) => void;
  onWindowPointerCancel: (event: TPointerEvent) => void;
  onWindowPointerMove: (event: TPointerEvent) => void;
  onWindowPointerUp: (event: TPointerEvent) => void;
  startFillDrag: (pointerId: number) => boolean;
}

type AutofillDragSession<TPreview> = GridDragLifecycleSession<
  AutofillDragModel<TPreview>,
  CellCoord,
  TPreview,
  AutofillDragCommitIntent
>;

export function createGridAutofillDragController<
  TPreview,
  TPointerEvent extends GridAutofillDragPointerEvent,
  TKeyboardEvent extends GridAutofillDragKeyboardEvent,
>({
  getActions,
  getCellFromPoint,
}: GridAutofillDragControllerInput<TPreview>): GridAutofillDragController<
  TPointerEvent,
  TKeyboardEvent
> {
  const dragSession: AutofillDragSession<TPreview> = createGridDragLifecycleSession();
  let activePointerId: number | null = null;

  const stopFillDrag = (commit: boolean, event?: TPointerEvent) => {
    if (activePointerId === null) return;
    if (event && event.pointerId !== activePointerId) return;

    const pointerId = activePointerId;
    const coord = event
      ? getCellFromPoint()(event.clientX, event.clientY, true)
      : null;
    const result = dragSession.stop({
      commit,
      target: coord,
    });
    const actions = getActions();
    if (!result) {
      activePointerId = null;
      actions.setFillPreview(null);
      return;
    }

    if (result.intent) {
      actions.commitAutofill(result.intent.target);
    }

    activePointerId = result.active ? pointerId : null;
    actions.setFillPreview(result.preview);
  };

  return {
    onWindowBlur: () => {
      stopFillDrag(false);
    },
    onWindowKeyDown: (event) => {
      if (activePointerId === null || event.key !== "Escape") return;
      stopFillDrag(false);
    },
    onWindowPointerCancel: (event) => {
      stopFillDrag(false, event);
    },
    onWindowPointerMove: (event) => {
      if (event.pointerId !== activePointerId) return;

      const coord = getCellFromPoint()(event.clientX, event.clientY, true);
      const snapshot = dragSession.update(coord);
      if (snapshot) {
        getActions().setFillPreview(snapshot.preview);
      }
    },
    onWindowPointerUp: (event) => {
      stopFillDrag(true, event);
    },
    startFillDrag: (pointerId) => {
      const actions = getActions();
      if (!actions.canStartAutofillDrag()) return false;

      const controller = createAutofillDragController({
        resolvePreview: actions.resolvePreview,
      });
      actions.focusGrid();
      actions.setFillPreview(dragSession.start(controller).preview);
      activePointerId = pointerId;
      return true;
    },
  };
}
