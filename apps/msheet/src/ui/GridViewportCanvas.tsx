import { memo, useLayoutEffect, useMemo, useRef } from "react";
import { gridRenderController } from "./grid-render-controller";
import type { GridViewportCanvasModel } from "./spreadsheet-ui-renderer";

interface GridViewportCanvasProps {
  fontVersion: number;
  model: GridViewportCanvasModel;
}

export const GridViewportCanvas = memo(function GridViewportCanvas({
  fontVersion,
  model,
}: GridViewportCanvasProps) {
  const { viewport } = model;
  const canvasRef = useRef<HTMLCanvasElement>(null);
  const paintCaches = useMemo(
    () => gridRenderController.createSheetCanvasPaintCaches(),
    [fontVersion],
  );

  useLayoutEffect(() => {
    const canvas = canvasRef.current;
    if (!canvas) return;

    gridRenderController.paintGridViewportCanvasModel({
      canvas,
      model,
      paintCaches,
      pixelRatio: getCanvasPixelRatio(),
    });
  }, [
    model,
    paintCaches,
  ]);

  return (
    <div
      className="sticky left-0 top-0 z-[1] h-0 w-0 pointer-events-none"
      aria-hidden="true"
    >
      <canvas
        ref={canvasRef}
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
