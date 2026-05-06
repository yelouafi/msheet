import { GridColumnHeaders } from "./GridColumnHeaders";
import { GridRowHeaders } from "./GridRowHeaders";
import { GridResizeOverlay } from "./GridResizeOverlay";
import { GridSurface } from "./GridSurface";
import { useGridController } from "./use-grid-controller";

export function Grid() {
  const {
    headersProps,
    resizeOverlayProps,
    rootProps,
    rowHeadersProps,
    surfaceProps,
  } = useGridController();

  return (
    <div {...rootProps}>
      <GridColumnHeaders {...headersProps} />

      {/* Body: row headers + cells */}
      <div className="flex">
        <GridRowHeaders {...rowHeadersProps} />
        <GridSurface {...surfaceProps} />
      </div>
      <GridResizeOverlay {...resizeOverlayProps} />
    </div>
  );
}
