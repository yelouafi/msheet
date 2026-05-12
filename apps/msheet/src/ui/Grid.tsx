import { GridResizeOverlay } from "./GridResizeOverlay";
import { GridSurface } from "./GridSurface";
import { GridViewportCanvas } from "./GridViewportCanvas";
import { useGridController } from "./use-grid-controller";

export function Grid() {
  const {
    resizeOverlayProps,
    rootProps,
    surfaceProps,
    viewportCanvasProps,
  } = useGridController();

  return (
    <div {...rootProps}>
      <GridViewportCanvas {...viewportCanvasProps} />
      <GridSurface {...surfaceProps} />
      <GridResizeOverlay {...resizeOverlayProps} />
    </div>
  );
}
