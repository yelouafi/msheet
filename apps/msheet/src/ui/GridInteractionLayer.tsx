import { memo } from "react";
import { CellEditor } from "./CellEditor";
import { FilterHeaderOverlay } from "./FilterHeaderOverlay";
import { GridContextMenuLayer } from "./GridContextMenuLayer";
import { TableTotalRowOverlay } from "./TableTotalRowOverlay";
import type { GridContextMenuState } from "./grid-context-menu-types";
import {
  type GridInteractionLayerHostModel,
  type GridWindowModel,
} from "./spreadsheet-ui-renderer";
import type { CellDisplayResolver } from "./spreadsheet-ui-session";
import type { GridLayoutMetrics } from "./spreadsheet-ui-layout";

interface GridInteractionLayerProps {
  cols: number;
  contextMenu: GridContextMenuState | null;
  hiddenColumnsKey: string;
  hiddenRowsKey: string;
  gridWindow: GridWindowModel;
  host: GridInteractionLayerHostModel;
  layout: GridLayoutMetrics;
  resolveMeasuredDisplay: CellDisplayResolver;
  rows: number;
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
  resolveMeasuredDisplay,
  rows,
  onCloseContextMenu,
}: GridInteractionLayerProps) {
  return (
    <div
      data-testid={host.testId}
      className={host.className}
      style={host.style}
    >
      <FilterHeaderOverlay
        gridWindow={gridWindow}
        layout={layout}
        resolveDisplayText={(cell) => resolveMeasuredDisplay(cell).text}
      />
      <TableTotalRowOverlay
        gridWindow={gridWindow}
        layout={layout}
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
