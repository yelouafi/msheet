import { GridInteractionLayer } from "./GridInteractionLayer";
import { GridViewportCanvas } from "./GridViewportCanvas";
import { useGridController } from "./use-grid-controller";
import { memo } from "react";

interface GridProps {
  viewportRevision?: number;
  zoom?: number;
}

export const Grid = memo(function Grid({ viewportRevision = 0, zoom = 1 }: GridProps) {
  const {
    interactionLayerProps,
    rootProps,
    viewportCanvasProps,
  } = useGridController(zoom, viewportRevision);

  return (
    <div {...rootProps}>
      <GridViewportCanvas {...viewportCanvasProps} />
      <GridInteractionLayer {...interactionLayerProps} />
    </div>
  );
});
