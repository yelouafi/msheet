import { memo } from "react";
import type { GridViewportCanvasModel } from "./spreadsheet-ui-renderer";

interface GridViewportCanvasProps {
  attachCanvasElement: (canvas: HTMLCanvasElement | null) => void;
  model: GridViewportCanvasModel;
}

export const GridViewportCanvas = memo(function GridViewportCanvas({
  attachCanvasElement,
  model,
}: GridViewportCanvasProps) {
  const { host } = model;

  return (
    <div
      className={host.root.className}
      aria-hidden={host.root.ariaHidden}
      style={host.root.style}
    >
      <canvas
        ref={attachCanvasElement}
        data-testid={host.canvas.testId}
        className={host.canvas.className}
        style={host.canvas.style}
      />
    </div>
  );
});
