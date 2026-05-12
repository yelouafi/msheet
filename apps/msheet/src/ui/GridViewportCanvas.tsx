import { memo, useCallback, useLayoutEffect, useRef } from "react";
import { gridRenderController } from "./grid-render-controller";
import type {
  GridViewportCanvasModel,
  GridViewportCanvasSurfaceController,
} from "./spreadsheet-ui-renderer";

interface GridViewportCanvasProps {
  fontVersion: number;
  model: GridViewportCanvasModel;
}

export const GridViewportCanvas = memo(function GridViewportCanvas({
  fontVersion,
  model,
}: GridViewportCanvasProps) {
  const { viewport } = model;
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

  return (
    <div
      className="sticky left-0 top-0 z-[1] h-0 w-0 pointer-events-none"
      aria-hidden="true"
    >
      <canvas
        ref={attachCanvas}
        data-testid="grid-viewport-canvas"
        className="absolute left-0 top-0 pointer-events-none"
        style={{
          width: `${viewport.width}px`,
          height: `${viewport.height}px`,
        }}
      />
    </div>
  );
});

function getCanvasPixelRatio(): number {
  return globalThis.window?.devicePixelRatio || 1;
}
