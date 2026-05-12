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

export interface GridAutofillDragMouseEvent {
  clientX: number;
  clientY: number;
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
  TMouseEvent extends GridAutofillDragMouseEvent,
  TKeyboardEvent extends GridAutofillDragKeyboardEvent,
> {
  onWindowKeyDown: (event: TKeyboardEvent) => void;
  onWindowMouseMove: (event: TMouseEvent) => void;
  onWindowMouseUp: (event: TMouseEvent) => void;
  startFillDrag: () => boolean;
}

type AutofillDragSession<TPreview> = GridDragLifecycleSession<
  AutofillDragModel<TPreview>,
  CellCoord,
  TPreview,
  AutofillDragCommitIntent
>;

export function createGridAutofillDragController<
  TPreview,
  TMouseEvent extends GridAutofillDragMouseEvent,
  TKeyboardEvent extends GridAutofillDragKeyboardEvent,
>({
  getActions,
  getCellFromPoint,
}: GridAutofillDragControllerInput<TPreview>): GridAutofillDragController<
  TMouseEvent,
  TKeyboardEvent
> {
  const dragSession: AutofillDragSession<TPreview> = createGridDragLifecycleSession();
  let active = false;

  const stopFillDrag = (commit: boolean, event?: TMouseEvent) => {
    if (!active) return;

    const coord = event
      ? getCellFromPoint()(event.clientX, event.clientY, true)
      : null;
    const result = dragSession.stop({
      commit,
      target: coord,
    });
    const actions = getActions();
    if (!result) {
      active = false;
      actions.setFillPreview(null);
      return;
    }

    if (result.intent) {
      actions.commitAutofill(result.intent.target);
    }

    active = result.active;
    actions.setFillPreview(result.preview);
  };

  return {
    onWindowKeyDown: (event) => {
      if (!active || event.key !== "Escape") return;
      stopFillDrag(false);
    },
    onWindowMouseMove: (event) => {
      if (!active) return;

      const coord = getCellFromPoint()(event.clientX, event.clientY, true);
      const snapshot = dragSession.update(coord);
      if (snapshot) {
        getActions().setFillPreview(snapshot.preview);
      }
    },
    onWindowMouseUp: (event) => {
      stopFillDrag(true, event);
    },
    startFillDrag: () => {
      const actions = getActions();
      if (!actions.canStartAutofillDrag()) return false;

      const controller = createAutofillDragController({
        resolvePreview: actions.resolvePreview,
      });
      actions.focusGrid();
      actions.setFillPreview(dragSession.start(controller).preview);
      active = true;
      return true;
    },
  };
}
