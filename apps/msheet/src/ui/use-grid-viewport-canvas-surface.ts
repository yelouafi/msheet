import { useCallback } from "react";
import { gridRenderController } from "./grid-render-controller";
import { useRendererCanvasSurface } from "./use-renderer-canvas-surface";
import type {
  GridViewportCanvasModel,
  GridViewportCanvasSurfaceController,
} from "./spreadsheet-ui-renderer";

interface UseGridViewportCanvasSurfaceInput {
  model: GridViewportCanvasModel;
}

export function useGridViewportCanvasSurface({
  model,
}: UseGridViewportCanvasSurfaceInput) {
  const createSurface = useCallback((canvas: HTMLCanvasElement) => (
    gridRenderController.createViewportCanvasSurfaceController({
      canvas,
      getPixelRatio: getCanvasPixelRatio,
    })
  ), []);
  const paintSurface = useCallback((surface: GridViewportCanvasSurfaceController) => {
    surface.paint({
      model,
      paintCacheKey: model.paintCacheKey,
    });
  }, [
    model,
  ]);

  return useRendererCanvasSurface({
    createSurface,
    paintSurface,
  });
}

function getCanvasPixelRatio(): number {
  return globalThis.window?.devicePixelRatio || 1;
}
