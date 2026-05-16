import { GridInteractionLayer } from "./GridInteractionLayer";
import { GridViewportCanvas } from "./GridViewportCanvas";
import { useGridController } from "./use-grid-controller";

export function Grid() {
  const {
    interactionLayerProps,
    rootProps,
    viewportCanvasProps,
  } = useGridController();

  return (
    <div {...rootProps}>
      <GridViewportCanvas {...viewportCanvasProps} />
      <GridInteractionLayer {...interactionLayerProps} />
    </div>
  );
}
