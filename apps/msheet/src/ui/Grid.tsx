import { GridInteractionLayer } from "./GridInteractionLayer";
import { GridViewportCanvas } from "./GridViewportCanvas";
import { useGridController } from "./use-grid-controller";
import { memo } from "react";

interface GridProps {
  showHeadings?: boolean;
  viewportRevision?: number;
  zoom?: number;
}

export const Grid = memo(function Grid({
  showHeadings = true,
  viewportRevision = 0,
  zoom = 1,
}: GridProps) {
  const {
    interactionLayerProps,
    rootProps,
    viewportCanvasProps,
  } = useGridController(zoom, viewportRevision, showHeadings);

  return (
    <div {...rootProps}>
      <GridViewportCanvas {...viewportCanvasProps} />
      <GridInteractionLayer {...interactionLayerProps} />
    </div>
  );
});
