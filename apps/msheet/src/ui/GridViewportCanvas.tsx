import { memo, useCallback } from "react";
import { useGridViewportCanvasSurface } from "./use-grid-viewport-canvas-surface";
import type { GridViewportCanvasModel } from "./spreadsheet-ui-renderer";
import type { GridRootSurfaceController } from "./grid-root-interaction-types";

interface GridViewportCanvasProps {
  attachCanvasElement: (canvas: HTMLCanvasElement | null) => void;
  model: GridViewportCanvasModel;
  surfaceController: GridRootSurfaceController;
}

export const GridViewportCanvas = memo(function GridViewportCanvas({
  attachCanvasElement,
  model,
  surfaceController,
}: GridViewportCanvasProps) {
  const { host } = model;
  const attachCanvasSurface = useGridViewportCanvasSurface({
    model,
  });
  const attachCanvas = useCallback(
    (canvas: HTMLCanvasElement | null) => {
      attachCanvasElement(canvas);
      attachCanvasSurface(canvas);
    },
    [
      attachCanvasElement,
      attachCanvasSurface,
    ],
  );
  const canvasStyle = surfaceController.surfaceCursor
    ? { ...host.canvas.style, cursor: surfaceController.surfaceCursor }
    : host.canvas.style;

  return (
    <div
      className={host.root.className}
      aria-hidden={host.root.ariaHidden}
      style={host.root.style}
    >
      <canvas
        ref={attachCanvas}
        data-testid={host.canvas.testId}
        className={host.canvas.className}
        style={canvasStyle}
        onPointerDown={surfaceController.onPointerDown}
        onPointerMove={surfaceController.onPointerMove}
        onPointerLeave={surfaceController.onPointerLeave}
        onDoubleClick={surfaceController.onDoubleClick}
        onContextMenu={surfaceController.onContextMenu}
      />
    </div>
  );
});
