import { GridInteractionLayer } from "./GridInteractionLayer";
import { GridViewportCanvas } from "./GridViewportCanvas";
import { useGridController } from "./use-grid-controller";

interface GridProps {
  zoom?: number;
}

export function Grid({ zoom = 1 }: GridProps) {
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
}
