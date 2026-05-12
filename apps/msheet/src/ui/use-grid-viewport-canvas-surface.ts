import { useCallback, useLayoutEffect, useRef } from "react";
import { gridRenderController } from "./grid-render-controller";
import type {
  GridViewportCanvasModel,
  GridViewportCanvasSurfaceController,
} from "./spreadsheet-ui-renderer";

interface UseGridViewportCanvasSurfaceInput {
  fontVersion: number;
  model: GridViewportCanvasModel;
}

export function useGridViewportCanvasSurface({
  fontVersion,
  model,
}: UseGridViewportCanvasSurfaceInput) {
  const canvasSurfaceRef = useRef<GridViewportCanvasSurfaceController | null>(
    null,
  );
  const attachCanvas = useCallback((canvas: HTMLCanvasElement | null) => {
    canvasSurfaceRef.current = canvas
      ? gridRenderController.createViewportCanvasSurfaceController({
          canvas,
          getPixelRatio: getCanvasPixelRatio,
        })
      : null;
  }, []);

  useLayoutEffect(() => {
    canvasSurfaceRef.current?.paint({
      model,
      paintCacheKey: fontVersion,
    });
  }, [
    fontVersion,
    model,
  ]);

  return attachCanvas;
}

function getCanvasPixelRatio(): number {
  return globalThis.window?.devicePixelRatio || 1;
}
