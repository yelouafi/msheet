import { memo } from "react";
import { useGridViewportCanvasSurface } from "./use-grid-viewport-canvas-surface";
import type { GridViewportCanvasModel } from "./spreadsheet-ui-renderer";
import type { GridRootSurfaceController } from "./use-grid-root-interaction-system";

interface GridViewportCanvasProps {
  model: GridViewportCanvasModel;
  surfaceController: GridRootSurfaceController;
}

export const GridViewportCanvas = memo(function GridViewportCanvas({
  model,
  surfaceController,
}: GridViewportCanvasProps) {
  const { host } = model;
  const attachCanvas = useGridViewportCanvasSurface({
    model,
  });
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
