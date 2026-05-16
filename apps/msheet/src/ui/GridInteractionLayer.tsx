import { memo, useRef } from "react";
import { CellEditor } from "./CellEditor";
import { FilterHeaderOverlay } from "./FilterHeaderOverlay";
import { GridContextMenuLayer } from "./GridContextMenuLayer";
import { GridResizeOverlay } from "./GridResizeOverlay";
import { TableTotalRowOverlay } from "./TableTotalRowOverlay";
import type {
  GridContextMenuRuntimePayload,
} from "./grid-context-menu-types";
import {
  type GridInteractionLayerHostModel,
  type GridRendererRuntimeModel,
  type GridRendererRuntimeWindowModel,
} from "./spreadsheet-ui-renderer";
import type { GridLayoutMetrics } from "./spreadsheet-ui-layout";
import type {
  FilterHeaderMenuModel,
  WorksheetFilterSort,
  WorksheetFilterTarget,
} from "./spreadsheet-ui-session";

type GridInteractionLayerSheetOverlayModel = GridRendererRuntimeModel<
  WorksheetFilterTarget,
  WorksheetFilterSort,
  FilterHeaderMenuModel
>["sheetOverlayModel"];

interface GridInteractionLayerProps {
  contextMenu: GridContextMenuRuntimePayload | null;
  gridWindow: GridRendererRuntimeWindowModel;
  host: GridInteractionLayerHostModel;
  layout: GridLayoutMetrics;
  sheetOverlayModel: GridInteractionLayerSheetOverlayModel;
  onCloseContextMenu: () => void;
}

export const GridInteractionLayer = memo(function GridInteractionLayer({
  contextMenu,
  gridWindow,
  host,
  layout,
  sheetOverlayModel,
  onCloseContextMenu,
}: GridInteractionLayerProps) {
  const overlayHostRef = useRef<HTMLDivElement | null>(null);

  return (
    <div
      ref={overlayHostRef}
      data-testid={host.testId}
      className={host.className}
      style={host.style}
    >
      <FilterHeaderOverlay
        model={sheetOverlayModel.filterHeader}
        overlayHostRef={overlayHostRef}
      />
      <TableTotalRowOverlay
        model={sheetOverlayModel.tableTotalRow}
        overlayHostRef={overlayHostRef}
      />
      <GridResizeOverlay model={sheetOverlayModel.resizePreview} />
      <CellEditor
        gridWindow={gridWindow}
        layout={layout}
      />
      <GridContextMenuLayer
        contextMenu={contextMenu}
        onClose={onCloseContextMenu}
      />
    </div>
  );
});
