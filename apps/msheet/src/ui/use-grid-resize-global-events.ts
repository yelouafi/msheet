import { useCallback } from "react";
import type { GridResizePreview } from "./grid-resize-types";
import { getGridResizeClientPos } from "./grid-resize-model";
import type { GridRootWindowDragController } from "./use-grid-root-controller";

interface UseGridResizeGlobalEventsOptions {
  finishResizeDrag: (commit: boolean) => void;
  resizePreview: GridResizePreview | null;
  updateResizePreview: (clientPos: number) => void;
}

export function useGridResizeGlobalEvents({
  finishResizeDrag,
  resizePreview,
  updateResizePreview,
}: UseGridResizeGlobalEventsOptions): GridRootWindowDragController {
  const onWindowMouseMove = useCallback((event: MouseEvent) => {
    if (!resizePreview) return;

    event.preventDefault();
    updateResizePreview(getGridResizeClientPos(resizePreview.axis, event));
  }, [resizePreview, updateResizePreview]);

  const onWindowMouseUp = useCallback(() => {
    if (!resizePreview) return;

    finishResizeDrag(true);
  }, [finishResizeDrag, resizePreview]);

  const onWindowKeyDown = useCallback((event: KeyboardEvent) => {
    if (!resizePreview || event.key !== "Escape") return;

    event.preventDefault();
    finishResizeDrag(false);
  }, [finishResizeDrag, resizePreview]);

  const onWindowBlur = useCallback(() => {
    if (!resizePreview) return;

    finishResizeDrag(false);
  }, [finishResizeDrag, resizePreview]);

  return {
    onWindowBlur,
    onWindowKeyDown,
    onWindowMouseMove,
    onWindowMouseUp,
  };
}
