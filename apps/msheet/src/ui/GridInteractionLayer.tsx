import { memo, useRef } from "react";
import { CellEditor } from "./CellEditor";
import { FilterHeaderOverlay, type FilterHeaderOverlayProps } from "./FilterHeaderOverlay";
import { GridContextMenuLayer } from "./GridContextMenuLayer";
import { TableTotalRowOverlay, type TableTotalRowOverlayProps } from "./TableTotalRowOverlay";
import type {
  GridContextMenuRuntimePayload,
} from "./grid-context-menu-types";
import {
  type GridInteractionLayerHostModel,
  type GridWindowModel,
} from "./spreadsheet-ui-renderer";
import type { GridLayoutMetrics } from "./spreadsheet-ui-layout";

export interface GridInteractionLayerSheetOverlayProps {
  filterHeader: Omit<FilterHeaderOverlayProps, "overlayHostRef">;
  tableTotalRow: Omit<TableTotalRowOverlayProps, "overlayHostRef">;
}

interface GridInteractionLayerProps {
  contextMenu: GridContextMenuRuntimePayload | null;
  gridWindow: GridWindowModel;
  host: GridInteractionLayerHostModel;
  layout: GridLayoutMetrics;
  sheetOverlay: GridInteractionLayerSheetOverlayProps;
  onCloseContextMenu: () => void;
}

export const GridInteractionLayer = memo(function GridInteractionLayer({
  contextMenu,
  gridWindow,
  host,
  layout,
  sheetOverlay,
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
        {...sheetOverlay.filterHeader}
        overlayHostRef={overlayHostRef}
      />
      <TableTotalRowOverlay
        {...sheetOverlay.tableTotalRow}
        overlayHostRef={overlayHostRef}
      />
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
