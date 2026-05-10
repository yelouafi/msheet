import { GridResizeOverlay } from "./GridResizeOverlay";
import { GridSurface } from "./GridSurface";
import { GridViewportCanvas } from "./GridViewportCanvas";
import { COL_HEADER_HEIGHT, ROW_HEADER_WIDTH } from "./layout/grid-constants";
import type { FreezePaneMetrics } from "./freeze-pane-layout";
import type { GridLayoutMetrics } from "./spreadsheet-ui-layout";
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
  freeze,
  layout,
}: {
  freeze: FreezePaneMetrics;
  layout: GridLayoutMetrics;
}) {
  return (
    <div
      data-testid="grid-scroll-sizer"
      aria-hidden="true"
      className="pointer-events-none"
      style={{
        width: `${ROW_HEADER_WIDTH + layout.width + freeze.width}px`,
        height: `${COL_HEADER_HEIGHT + layout.height + freeze.height}px`,
      }}
    />
  );
}
