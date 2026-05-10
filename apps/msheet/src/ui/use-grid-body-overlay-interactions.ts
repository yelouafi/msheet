import {
  useCallback,
  useState,
  type PointerEvent as ReactPointerEvent,
} from "react";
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
    setBodyOverlayCursor(
      interactionResolver.getBodyOverlayHit(event.clientX, event.clientY)?.cursor ?? null,
    );
  }, [interactionResolver]);

  const onBodyOverlayPointerLeave = useCallback(() => {
    setBodyOverlayCursor(null);
  }, []);

  const onBodyOverlayPointerDown = useCallback((event: ReactPointerEvent<HTMLDivElement>) => {
    if (!event.isPrimary) return false;
    if (event.pointerType === "mouse" && event.button !== 0) return false;

    const hit = interactionResolver.getBodyOverlayHit(event.clientX, event.clientY);
    if (!hit) return false;

    event.preventDefault();
    event.stopPropagation();

    if (hit.kind === "table-resize") {
      return startTableResizeDrag(hit.table);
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
