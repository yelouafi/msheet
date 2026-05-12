import { memo } from "react";
import { CellEditor } from "./CellEditor";
import { FilterHeaderOverlay } from "./FilterHeaderOverlay";
import { GridContextMenuLayer } from "./GridContextMenuLayer";
import { TableTotalRowOverlay } from "./TableTotalRowOverlay";
import type { GridContextMenuState } from "./grid-context-menu-types";
import type { FreezePaneMetrics } from "./freeze-pane-layout";
import { getGridSurfaceElementProps } from "./grid-dom-bridge";
import type { GridWindowModel } from "./spreadsheet-ui-renderer";
import type { CellDisplayResolver } from "./spreadsheet-ui-session";
import type { GridLayoutMetrics } from "./spreadsheet-ui-layout";
import type { GridRootSurfaceController } from "./use-grid-root-interaction-system";

interface GridSurfaceProps {
  cols: number;
  contextMenu: GridContextMenuState | null;
  hiddenColumnsKey: string;
  hiddenRowsKey: string;
  freeze: FreezePaneMetrics;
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
  freeze,
  gridWindow,
  layout,
  resolveMeasuredDisplay,
  rows,
  surfaceController,
  onCloseContextMenu,
}: GridSurfaceProps) {
  const surfaceElementProps = getGridSurfaceElementProps({
    freeze,
    layout,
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
        layout={layout}
        renderTransaction={gridWindow.renderTransaction}
      />
      <CellEditor
        layout={layout}
        renderTransaction={gridWindow.renderTransaction}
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
