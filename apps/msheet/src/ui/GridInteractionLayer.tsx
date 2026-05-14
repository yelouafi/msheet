import { memo } from "react";
import { CellEditor } from "./CellEditor";
import { FilterHeaderOverlay, type FilterHeaderOverlayProps } from "./FilterHeaderOverlay";
import { GridContextMenuLayer } from "./GridContextMenuLayer";
import { TableTotalRowOverlay, type TableTotalRowOverlayProps } from "./TableTotalRowOverlay";
import type { GridContextMenuState } from "./grid-context-menu-types";
import {
  type GridInteractionLayerHostModel,
  type GridWindowModel,
} from "./spreadsheet-ui-renderer";
import type { GridLayoutMetrics } from "./spreadsheet-ui-layout";

export interface GridInteractionLayerSheetOverlayProps {
  filterHeader: FilterHeaderOverlayProps;
  tableTotalRow: TableTotalRowOverlayProps;
}

interface GridInteractionLayerProps {
  cols: number;
  contextMenu: GridContextMenuState | null;
  hiddenColumnsKey: string;
  hiddenRowsKey: string;
  gridWindow: GridWindowModel;
  host: GridInteractionLayerHostModel;
  layout: GridLayoutMetrics;
  rows: number;
  sheetOverlay: GridInteractionLayerSheetOverlayProps;
  onCloseContextMenu: () => void;
}

export const GridInteractionLayer = memo(function GridInteractionLayer({
  cols,
  contextMenu,
  hiddenColumnsKey,
  hiddenRowsKey,
  gridWindow,
  host,
  layout,
  rows,
  sheetOverlay,
  onCloseContextMenu,
}: GridInteractionLayerProps) {
  return (
    <div
      data-testid={host.testId}
      className={host.className}
      style={host.style}
    >
      <FilterHeaderOverlay
        {...sheetOverlay.filterHeader}
      />
      <TableTotalRowOverlay
        {...sheetOverlay.tableTotalRow}
      />
      <CellEditor
        gridWindow={gridWindow}
        layout={layout}
      />
      <GridContextMenuLayer
        cols={cols}
        contextMenu={contextMenu}
        hiddenColumnsKey={hiddenColumnsKey}
        hiddenRowsKey={hiddenRowsKey}
        onClose={onCloseContextMenu}
        rows={rows}
      />
    </div>
  );
});
