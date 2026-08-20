import { GridInteractionLayer } from "./GridInteractionLayer";
import { GridViewportCanvas } from "./GridViewportCanvas";
import { useGridController } from "./use-grid-controller";
import { memo } from "react";
import type { GridPageViewMode } from "./spreadsheet-ui-renderer";
import type {
  GridSplitPaneAxis,
  GridSplitPanePreference,
} from "./spreadsheet-ui-renderer";
import { GridSplitPaneOverlay } from "./GridSplitPaneOverlay";

interface GridProps {
  formatPainterActive?: boolean;
  onOpenPasteSpecial?: () => void;
  onOpenRemoveDuplicates?: () => void;
  onOpenHyperlink?: () => void;
  pageViewMode?: GridPageViewMode;
  splitPane?: GridSplitPanePreference;
  splitPaneSheetId?: string;
  onSplitPaneRatioChange?: (axis: GridSplitPaneAxis, ratio: number | null) => void;
  showFormulas?: boolean;
  showHeadings?: boolean;
  viewportRevision?: number;
  zoom?: number;
}

export const Grid = memo(function Grid({
  formatPainterActive = false,
  onOpenPasteSpecial = () => {},
  onOpenRemoveDuplicates = () => {},
  onOpenHyperlink = () => {},
  pageViewMode = "normal",
  splitPane,
  splitPaneSheetId,
  onSplitPaneRatioChange = () => {},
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
    splitPane,
    splitPaneSheetId,
  );

  return (
    <div
      {...rootProps}
      data-format-painter-active={formatPainterActive ? "true" : undefined}
    >
      <GridViewportCanvas
        {...viewportCanvasProps}
        formatPainterActive={formatPainterActive}
      />
      <GridInteractionLayer
        {...interactionLayerProps}
        onOpenPasteSpecial={onOpenPasteSpecial}
        onOpenRemoveDuplicates={onOpenRemoveDuplicates}
        onOpenHyperlink={onOpenHyperlink}
      />
      <GridSplitPaneOverlay
        model={viewportCanvasProps.model.frameModel.renderTransaction.splitPane}
        onRatioChange={onSplitPaneRatioChange}
      />
    </div>
  );
});
