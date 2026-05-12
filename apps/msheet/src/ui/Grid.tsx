import { GridResizeOverlay } from "./GridResizeOverlay";
import { GridSurface } from "./GridSurface";
import { GridViewportCanvas } from "./GridViewportCanvas";
import type { GridScrollSizerElementHostModel } from "./spreadsheet-ui-renderer";
import { useGridController } from "./use-grid-controller";

export function Grid() {
  const {
    resizeOverlayProps,
    rootProps,
    scrollSizerProps,
    surfaceProps,
    viewportCanvasProps,
  } = useGridController();

  return (
    <div {...rootProps}>
      <GridViewportCanvas {...viewportCanvasProps} />
      <GridScrollSizer {...scrollSizerProps} />
      <GridSurface {...surfaceProps} />
      <GridResizeOverlay {...resizeOverlayProps} />
    </div>
  );
}

function GridScrollSizer({
  host,
}: {
  host: GridScrollSizerElementHostModel;
}) {
  return (
    <div
      data-testid={host.testId}
      aria-hidden={host.ariaHidden}
      className={host.className}
      style={host.style}
    />
  );
}
