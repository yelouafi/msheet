import {
  useMemo,
  useState,
  type PointerEvent as ReactPointerEvent,
} from "react";
import {
  createGridSurfaceBodyOverlayController,
  type GridSurfaceBodyOverlayController,
} from "./spreadsheet-ui-renderer";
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
  onBodyOverlayPointerDown: (event: ReactPointerEvent<HTMLElement>) => boolean;
  onBodyOverlayPointerLeave: () => void;
  onBodyOverlayPointerMove: (event: ReactPointerEvent<HTMLElement>) => void;
} {
  const [bodyOverlayCursor, setBodyOverlayCursor] = useState<string | null>(null);
  const bodyOverlayController = useMemo<GridSurfaceBodyOverlayController<ReactPointerEvent<HTMLElement>>>(
    () => createGridSurfaceBodyOverlayController({
      actions: {
        setCursor: setBodyOverlayCursor,
        startFillDrag,
        startTableResizeDrag,
      },
      getInteractionResolver: () => interactionResolver,
    }),
    [
      interactionResolver,
      startFillDrag,
      startTableResizeDrag,
    ],
  );

  return {
    bodyOverlayCursor,
    onBodyOverlayPointerDown: bodyOverlayController.onPointerDown,
    onBodyOverlayPointerLeave: bodyOverlayController.onPointerLeave,
    onBodyOverlayPointerMove: bodyOverlayController.onPointerMove,
  };
}
