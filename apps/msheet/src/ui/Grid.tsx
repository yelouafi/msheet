import { GridInteractionLayer } from "./GridInteractionLayer";
import { GridResizeOverlay } from "./GridResizeOverlay";
import { GridViewportCanvas } from "./GridViewportCanvas";
import { useGridController } from "./use-grid-controller";

export function Grid() {
  const {
    interactionLayerProps,
    resizeOverlayProps,
    rootProps,
    viewportCanvasProps,
  } = useGridController();

  return (
    <div {...rootProps}>
      <GridViewportCanvas {...viewportCanvasProps} />
      <GridInteractionLayer {...interactionLayerProps} />
      <GridResizeOverlay {...resizeOverlayProps} />
    </div>
  );
}
