import { GridColumnHeaders } from "./GridColumnHeaders";
import { GridRowHeaders } from "./GridRowHeaders";
import { GridResizeOverlay } from "./GridResizeOverlay";
import { GridSurface } from "./GridSurface";
import { GridViewportCanvas } from "./GridViewportCanvas";
import { COL_HEADER_HEIGHT, ROW_HEADER_WIDTH } from "./layout/grid-constants";
import { useGridController } from "./use-grid-controller";

export function Grid() {
  const {
    headersProps,
    resizeOverlayProps,
    rootProps,
    rowHeadersProps,
    surfaceProps,
    viewportCanvasProps,
  } = useGridController();

  return (
    <div {...rootProps}>
      <GridViewportCanvas {...viewportCanvasProps} />
      <GridCornerHeader />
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

function GridCornerHeader() {
  return (
    <div
      className="sticky top-0 left-0 z-[60]"
      style={{
        width: `${ROW_HEADER_WIDTH}px`,
        height: `${COL_HEADER_HEIGHT}px`,
        marginBottom: `-${COL_HEADER_HEIGHT}px`,
      }}
    >
      <div
        data-testid="corner-header-hitbox"
        aria-label="Select all cells"
        className="absolute top-0 left-0 z-50 cursor-pointer"
        style={{
          backgroundColor: "rgba(249, 250, 251, 0.001)",
          pointerEvents: "none",
          width: `${ROW_HEADER_WIDTH}px`,
          height: `${COL_HEADER_HEIGHT}px`,
        }}
      />
    </div>
  );
}
