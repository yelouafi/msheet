import {
  useMemo,
  useState,
} from "react";
import {
  createGridSurfaceBodyOverlayController,
  type GridSurfaceBodyOverlayController,
} from "./spreadsheet-ui-renderer";
import type {
  GridRootSurfacePointerEvent,
} from "./grid-root-interaction-types";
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
  onBodyOverlayPointerDown: (event: GridRootSurfacePointerEvent) => boolean;
  onBodyOverlayPointerLeave: () => void;
  onBodyOverlayPointerMove: (event: GridRootSurfacePointerEvent) => void;
} {
  const [bodyOverlayCursor, setBodyOverlayCursor] = useState<string | null>(null);
  const bodyOverlayController = useMemo<GridSurfaceBodyOverlayController<GridRootSurfacePointerEvent>>(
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
