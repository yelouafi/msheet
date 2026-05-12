import { memo } from "react";
import { CellEditor } from "./CellEditor";
import { FilterHeaderOverlay } from "./FilterHeaderOverlay";
import { GridContextMenuLayer } from "./GridContextMenuLayer";
import { TableTotalRowOverlay } from "./TableTotalRowOverlay";
import type { GridContextMenuState } from "./grid-context-menu-types";
import { getGridSurfaceElementProps } from "./grid-dom-bridge";
import {
  createGridSurfaceElementHostModel,
  type GridWindowModel,
} from "./spreadsheet-ui-renderer";
import type { CellDisplayResolver } from "./spreadsheet-ui-session";
import type { GridLayoutMetrics } from "./spreadsheet-ui-layout";
import type { GridRootSurfaceController } from "./use-grid-root-interaction-system";

interface GridSurfaceProps {
  cols: number;
  contextMenu: GridContextMenuState | null;
  hiddenColumnsKey: string;
  hiddenRowsKey: string;
  gridWindow: GridWindowModel;
  layout: GridLayoutMetrics;
  resolveMeasuredDisplay: CellDisplayResolver;
  rows: number;
  surfaceController: GridRootSurfaceController;
  onCloseContextMenu: () => void;
}

export const GridSurface = memo(function GridSurface({
  cols,
  contextMenu,
  hiddenColumnsKey,
  hiddenRowsKey,
  gridWindow,
  layout,
  resolveMeasuredDisplay,
  rows,
  surfaceController,
  onCloseContextMenu,
}: GridSurfaceProps) {
  const surfaceElementHost = createGridSurfaceElementHostModel({
    layout,
    renderTransaction: gridWindow.renderTransaction,
    surfaceCursor: surfaceController.surfaceCursor,
  });
  const surfaceElementProps = getGridSurfaceElementProps({
    host: surfaceElementHost,
    surfaceController,
  });

  return (
    <div {...surfaceElementProps}>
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
