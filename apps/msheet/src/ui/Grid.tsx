import { GridInteractionLayer } from "./GridInteractionLayer";
import { GridViewportCanvas } from "./GridViewportCanvas";
import { useGridController } from "./use-grid-controller";
import { memo } from "react";

interface GridProps {
  zoom?: number;
}

export const Grid = memo(function Grid({ zoom = 1 }: GridProps) {
  const {
    interactionLayerProps,
    rootProps,
    viewportCanvasProps,
  } = useGridController(zoom);

  return (
    <div {...rootProps}>
      <GridViewportCanvas {...viewportCanvasProps} />
      <GridInteractionLayer {...interactionLayerProps} />
    </div>
  );
});
