import { useEffect } from "react";
import type { GridResizePreview } from "./grid-resize-types";
import { getGridResizeClientPos } from "./grid-resize-model";

interface UseGridResizeGlobalEventsOptions {
  finishResizeDrag: (commit: boolean) => void;
  resizePreview: GridResizePreview | null;
  updateResizePreview: (clientPos: number) => void;
}

export function useGridResizeGlobalEvents({
  finishResizeDrag,
  resizePreview,
  updateResizePreview,
}: UseGridResizeGlobalEventsOptions): void {
  useEffect(() => {
    if (!resizePreview) return;

    const handleWindowMouseMove = (event: MouseEvent) => {
      event.preventDefault();
      updateResizePreview(getGridResizeClientPos(resizePreview.axis, event));
    };

    const handleWindowMouseUp = () => {
      finishResizeDrag(true);
    };

    const handleWindowKeyDown = (event: KeyboardEvent) => {
      if (event.key === "Escape") {
        event.preventDefault();
        finishResizeDrag(false);
      }
    };

    const handleWindowBlur = () => {
      finishResizeDrag(false);
    };

    document.addEventListener("mousemove", handleWindowMouseMove);
    document.addEventListener("mouseup", handleWindowMouseUp);
    document.addEventListener("keydown", handleWindowKeyDown);
    window.addEventListener("blur", handleWindowBlur);

    return () => {
      document.removeEventListener("mousemove", handleWindowMouseMove);
      document.removeEventListener("mouseup", handleWindowMouseUp);
      document.removeEventListener("keydown", handleWindowKeyDown);
      window.removeEventListener("blur", handleWindowBlur);
    };
  }, [finishResizeDrag, resizePreview, updateResizePreview]);
}
