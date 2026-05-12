import type { SelectionState } from "@msheet/core/types";
import type {
  GridTableSelectionPointerDownIntent,
} from "./grid-interaction-intents";
import {
  isGridSurfaceTableSelectionEvent,
  resolveGridSurfaceTableSelectionCursor,
  resolveGridSurfaceTableSelectionPointerDownIntent,
} from "./grid-surface-interaction-intents";
import type { GridSurfaceInteractionResolver } from "./grid-surface-interaction-resolver";

export interface GridSurfaceTableSelectionMouseEvent {
  clientX: number;
  clientY: number;
}

export interface GridSurfaceTableSelectionPointerEvent extends GridSurfaceTableSelectionMouseEvent {
  button: number;
  buttons: number;
  ctrlKey: boolean;
  detail: number;
  isPrimary: boolean;
  metaKey: boolean;
  pointerType: string;
  preventDefault: () => void;
}

export interface GridSurfaceTableSelectionActions {
  selectTableRange: (
    intent: GridTableSelectionPointerDownIntent,
    additive: boolean,
  ) => void;
  setCursor: (cursor: string | null) => void;
}

export interface GridSurfaceTableSelectionControllerInput {
  actions: GridSurfaceTableSelectionActions;
  getFormulaMode: () => boolean;
  getInteractionResolver: () => GridSurfaceInteractionResolver;
  getSelection: () => SelectionState;
}

export interface GridSurfaceTableSelectionController<
  TPointerEvent extends GridSurfaceTableSelectionPointerEvent,
  TMouseEvent extends GridSurfaceTableSelectionMouseEvent,
> {
  isTableSelectionEvent: (event: TMouseEvent) => boolean;
  onPointerDown: (event: TPointerEvent) => boolean;
  onPointerLeave: () => void;
  onPointerMove: (event: TPointerEvent) => void;
}

export function createGridSurfaceTableSelectionController<
  TPointerEvent extends GridSurfaceTableSelectionPointerEvent,
  TMouseEvent extends GridSurfaceTableSelectionMouseEvent,
>({
  actions,
  getFormulaMode,
  getInteractionResolver,
  getSelection,
}: GridSurfaceTableSelectionControllerInput): GridSurfaceTableSelectionController<TPointerEvent, TMouseEvent> {
  return {
    isTableSelectionEvent: (event) => isGridSurfaceTableSelectionEvent({
      clientX: event.clientX,
      clientY: event.clientY,
      formulaMode: getFormulaMode(),
      interactionResolver: getInteractionResolver(),
    }),
    onPointerDown: (event) => {
      if (!event.isPrimary) return false;
      if (event.pointerType === "mouse" && event.button !== 0) return false;

      const intent = resolveGridSurfaceTableSelectionPointerDownIntent({
        clientX: event.clientX,
        clientY: event.clientY,
        detail: event.detail,
        formulaMode: getFormulaMode(),
        interactionResolver: getInteractionResolver(),
        selection: getSelection(),
      });
      if (!intent) return false;

      event.preventDefault();

      actions.selectTableRange(intent, event.metaKey || event.ctrlKey);
      actions.setCursor(intent.cursor);
      return true;
    },
    onPointerLeave: () => {
      actions.setCursor(null);
    },
    onPointerMove: (event) => {
      if (event.buttons !== 0) return;

      actions.setCursor(resolveGridSurfaceTableSelectionCursor({
        clientX: event.clientX,
        clientY: event.clientY,
        formulaMode: getFormulaMode(),
        interactionResolver: getInteractionResolver(),
      }));
    },
  };
}
