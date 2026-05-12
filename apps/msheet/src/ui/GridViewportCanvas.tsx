import { memo } from "react";
import { useGridViewportCanvasSurface } from "./use-grid-viewport-canvas-surface";
import type { GridViewportCanvasModel } from "./spreadsheet-ui-renderer";

interface GridViewportCanvasProps {
  fontVersion: number;
  model: GridViewportCanvasModel;
}

export const GridViewportCanvas = memo(function GridViewportCanvas({
  fontVersion,
  model,
}: GridViewportCanvasProps) {
  const { host } = model;
  const attachCanvas = useGridViewportCanvasSurface({
    fontVersion,
    model,
  });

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
