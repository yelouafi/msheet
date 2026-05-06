import { useEffect } from "react";
import type { GridResizePreview } from "./grid-resize-types";
import { getGridResizeCursor } from "./grid-resize-model";

export function useGridResizeCursorEffect(resizePreview: GridResizePreview | null): void {
  useEffect(() => {
    if (!resizePreview) return;

    const root = document.documentElement;
    const body = document.body;
    const cursor = getGridResizeCursor(resizePreview.axis);
    const previousRootCursor = root.style.cursor;
    const previousBodyCursor = body.style.cursor;
    const previousBodyUserSelect = body.style.userSelect;

    root.style.cursor = cursor;
    body.style.cursor = cursor;
    body.style.userSelect = "none";

    return () => {
      root.style.cursor = previousRootCursor;
      body.style.cursor = previousBodyCursor;
      body.style.userSelect = previousBodyUserSelect;
    };
  }, [resizePreview]);
}
