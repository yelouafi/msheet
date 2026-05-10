import { memo, useLayoutEffect, useMemo, useRef } from "react";
import { gridRenderController } from "./grid-render-controller";
import type { GridViewportState } from "./layout/grid-viewport-state";
import type { GridFrameSnapshot } from "./grid-frame-snapshot";
import type { SheetCanvasPaintCaches } from "./spreadsheet-ui-renderer";

interface GridViewportCanvasProps {
  frameSnapshot: GridFrameSnapshot;
  fontVersion: number;
  viewport: GridViewportState;
}

export const GridViewportCanvas = memo(function GridViewportCanvas({
  frameSnapshot,
  fontVersion,
  viewport,
}: GridViewportCanvasProps) {
  const canvasRef = useRef<HTMLCanvasElement>(null);
  const paintCaches = useMemo<SheetCanvasPaintCaches>(() => ({
    textLayout: new Map(),
    fontMetrics: new Map(),
  }), [fontVersion]);

  useLayoutEffect(() => {
    const canvas = canvasRef.current;
    if (!canvas) return;

    gridRenderController.paintGridViewportFrame({
      canvas,
      frameModel: frameSnapshot,
      paintCaches,
      pixelRatio: getCanvasPixelRatio(),
    });
  }, [
    frameSnapshot,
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
