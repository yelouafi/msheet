import { useMemo } from "react";
import {
  createGridRootInteractionSystem,
} from "./spreadsheet-ui-renderer";
import type { GridInteractionControllers } from "./use-grid-interaction-controllers";
import type {
  GridRootInteractionSystem,
  GridRootWindowDragController,
} from "./use-grid-root-controller";

interface UseGridRootInteractionSystemOptions {
  autofillDragController: GridRootWindowDragController;
  interactionControllers: GridInteractionControllers;
  resizeDragController: GridRootWindowDragController;
  tableResizeDragController: GridRootWindowDragController;
}

export function useGridRootInteractionSystem({
  autofillDragController,
  interactionControllers,
  resizeDragController,
  tableResizeDragController,
}: UseGridRootInteractionSystemOptions): GridRootInteractionSystem {
  return useMemo(
    () =>
      createGridRootInteractionSystem({
        ...interactionControllers,
        windowDragControllers: [
          resizeDragController,
          tableResizeDragController,
          autofillDragController,
        ],
      }),
    [
      autofillDragController,
      interactionControllers,
      resizeDragController,
      tableResizeDragController,
    ],
  );
}
