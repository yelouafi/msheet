import { GridInteractionLayer } from "./GridInteractionLayer";
import { GridViewportCanvas } from "./GridViewportCanvas";
import { useGridController } from "./use-grid-controller";
import { memo } from "react";
import type { GridPageViewMode } from "./spreadsheet-ui-renderer";

interface GridProps {
  pageViewMode?: GridPageViewMode;
  showFormulas?: boolean;
  showHeadings?: boolean;
  viewportRevision?: number;
  zoom?: number;
}

export const Grid = memo(function Grid({
  pageViewMode = "normal",
  showFormulas = false,
  showHeadings = true,
  viewportRevision = 0,
  zoom = 1,
}: GridProps) {
  const {
    interactionLayerProps,
    rootProps,
    viewportCanvasProps,
  } = useGridController(
    zoom,
    viewportRevision,
    showHeadings,
    showFormulas,
    pageViewMode,
  );

  return (
    <div {...rootProps}>
      <GridViewportCanvas {...viewportCanvasProps} />
      <GridInteractionLayer {...interactionLayerProps} />
    </div>
  );
});
