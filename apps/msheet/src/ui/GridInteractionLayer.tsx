import { memo } from "react";
import { CellEditor } from "./CellEditor";
import { FilterHeaderOverlay } from "./FilterHeaderOverlay";
import { GridContextMenuLayer } from "./GridContextMenuLayer";
import { TableTotalRowOverlay } from "./TableTotalRowOverlay";
import type { GridContextMenuState } from "./grid-context-menu-types";
import { getGridInteractionLayerElementProps } from "./grid-dom-bridge";
import {
  type GridInteractionLayerHostModel,
  type GridWindowModel,
} from "./spreadsheet-ui-renderer";
import type { CellDisplayResolver } from "./spreadsheet-ui-session";
import type { GridLayoutMetrics } from "./spreadsheet-ui-layout";
import type { GridRootSurfaceController } from "./use-grid-root-interaction-system";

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
  surfaceController: GridRootSurfaceController;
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
  surfaceController,
  onCloseContextMenu,
}: GridInteractionLayerProps) {
  const interactionLayerElementProps = getGridInteractionLayerElementProps({
    host,
    surfaceController,
  });

  return (
    <div {...interactionLayerElementProps}>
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
