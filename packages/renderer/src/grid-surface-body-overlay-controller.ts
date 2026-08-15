import type { SpreadsheetTable } from "@msheet/core/types";
import {
  resolveGridSurfaceBodyOverlayCursor,
  resolveGridSurfaceBodyOverlayPointerDownIntent,
} from "./grid-surface-interaction-intents";
import type { GridSurfaceInteractionResolver } from "./grid-surface-interaction-resolver";

export interface GridSurfaceBodyOverlayPointerEvent {
  button: number;
  buttons: number;
  clientX: number;
  clientY: number;
  isPrimary: boolean;
  pointerId: number;
  pointerType: string;
  preventDefault: () => void;
  stopPropagation: () => void;
}

export interface GridSurfaceBodyOverlayActions {
  setCursor: (cursor: string | null) => void;
  startFillDrag: (pointerId: number) => boolean;
  startTableResizeDrag: (table: SpreadsheetTable, pointerId: number) => boolean;
}

export interface GridSurfaceBodyOverlayControllerInput {
  actions: GridSurfaceBodyOverlayActions;
  getInteractionResolver: () => GridSurfaceInteractionResolver;
}

export interface GridSurfaceBodyOverlayController<TPointerEvent extends GridSurfaceBodyOverlayPointerEvent> {
  onPointerDown: (event: TPointerEvent) => boolean;
  onPointerLeave: () => void;
  onPointerMove: (event: TPointerEvent) => void;
}

export function createGridSurfaceBodyOverlayController<
  TPointerEvent extends GridSurfaceBodyOverlayPointerEvent,
>({
  actions,
  getInteractionResolver,
}: GridSurfaceBodyOverlayControllerInput): GridSurfaceBodyOverlayController<TPointerEvent> {
  return {
    onPointerDown: (event) => {
      if (!event.isPrimary) return false;
      if (event.pointerType === "mouse" && event.button !== 0) return false;

      const intent = resolveGridSurfaceBodyOverlayPointerDownIntent({
        clientX: event.clientX,
        clientY: event.clientY,
        interactionResolver: getInteractionResolver(),
      });
      if (!intent) return false;

      event.preventDefault();
      event.stopPropagation();

      if (intent.kind === "table-resize-drag") {
        return actions.startTableResizeDrag(intent.table, event.pointerId);
      }

      return actions.startFillDrag(event.pointerId);
    },
    onPointerLeave: () => {
      actions.setCursor(null);
    },
    onPointerMove: (event) => {
      if (event.buttons !== 0) return;

      actions.setCursor(resolveGridSurfaceBodyOverlayCursor({
        clientX: event.clientX,
        clientY: event.clientY,
        interactionResolver: getInteractionResolver(),
      }));
    },
  };
}
