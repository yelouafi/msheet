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
  const { host } = model;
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
      className={host.root.className}
      aria-hidden={host.root.ariaHidden}
    >
      <canvas
        ref={attachCanvas}
        data-testid={host.canvas.testId}
        className={host.canvas.className}
        style={host.canvas.style}
      />
    </div>
  );
});

function getCanvasPixelRatio(): number {
  return globalThis.window?.devicePixelRatio || 1;
}
