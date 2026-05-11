import {
  useCallback,
  useState,
  type PointerEvent as ReactPointerEvent,
} from "react";
import {
  resolveGridSurfaceBodyOverlayCursor,
  resolveGridSurfaceBodyOverlayPointerDownIntent,
} from "./grid-surface-interaction-intents";
import type { GridInteractionResolver } from "./use-grid-interaction-resolver";
import type { SpreadsheetTable } from "./spreadsheet-ui-session";

interface UseGridBodyOverlayInteractionsOptions {
  interactionResolver: GridInteractionResolver;
  startFillDrag: () => boolean;
  startTableResizeDrag: (table: SpreadsheetTable) => boolean;
}

export function useGridBodyOverlayInteractions({
  interactionResolver,
  startFillDrag,
  startTableResizeDrag,
}: UseGridBodyOverlayInteractionsOptions): {
  bodyOverlayCursor: string | null;
  onBodyOverlayPointerDown: (event: ReactPointerEvent<HTMLDivElement>) => boolean;
  onBodyOverlayPointerLeave: () => void;
  onBodyOverlayPointerMove: (event: ReactPointerEvent<HTMLDivElement>) => void;
} {
  const [bodyOverlayCursor, setBodyOverlayCursor] = useState<string | null>(null);

  const onBodyOverlayPointerMove = useCallback((event: ReactPointerEvent<HTMLDivElement>) => {
    if (event.buttons !== 0) return;
    setBodyOverlayCursor(resolveGridSurfaceBodyOverlayCursor({
      clientX: event.clientX,
      clientY: event.clientY,
      interactionResolver,
    }));
  }, [interactionResolver]);

  const onBodyOverlayPointerLeave = useCallback(() => {
    setBodyOverlayCursor(null);
  }, []);

  const onBodyOverlayPointerDown = useCallback((event: ReactPointerEvent<HTMLDivElement>) => {
    if (!event.isPrimary) return false;
    if (event.pointerType === "mouse" && event.button !== 0) return false;

    const intent = resolveGridSurfaceBodyOverlayPointerDownIntent({
      clientX: event.clientX,
      clientY: event.clientY,
      interactionResolver,
    });
    if (!intent) return false;

    event.preventDefault();
    event.stopPropagation();

    if (intent.kind === "table-resize-drag") {
      return startTableResizeDrag(intent.table);
    }

    return startFillDrag();
  }, [interactionResolver, startFillDrag, startTableResizeDrag]);

  return {
    bodyOverlayCursor,
    onBodyOverlayPointerDown,
    onBodyOverlayPointerLeave,
    onBodyOverlayPointerMove,
  };
}
