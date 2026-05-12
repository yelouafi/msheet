import { memo } from "react";
import { CellEditor } from "./CellEditor";
import { FilterHeaderOverlay } from "./FilterHeaderOverlay";
import { GridContextMenuLayer } from "./GridContextMenuLayer";
import { TableTotalRowOverlay } from "./TableTotalRowOverlay";
import type { GridContextMenuState } from "./grid-context-menu-types";
import type { FreezePaneMetrics } from "./freeze-pane-layout";
import { getGridSurfaceElementProps } from "./grid-surface-controller-adapter";
import type { GridRenderTransaction } from "./spreadsheet-ui-renderer";
import type { CellDisplayResolver } from "./spreadsheet-ui-session";
import type { GridLayoutMetrics, GridWindow } from "./spreadsheet-ui-layout";
import type { GridRootSurfaceController } from "./use-grid-root-interaction-system";

interface GridSurfaceProps {
  cols: number;
  contextMenu: GridContextMenuState | null;
  hiddenColumnsKey: string;
  hiddenRowsKey: string;
  freeze: FreezePaneMetrics;
  layout: GridLayoutMetrics;
  renderTransaction: GridRenderTransaction;
  resolveMeasuredDisplay: CellDisplayResolver;
  rows: number;
  surfaceController: GridRootSurfaceController;
  visibleWindow: GridWindow;
  onCloseContextMenu: () => void;
}

export const GridSurface = memo(function GridSurface({
  cols,
  contextMenu,
  hiddenColumnsKey,
  hiddenRowsKey,
  freeze,
  layout,
  renderTransaction,
  resolveMeasuredDisplay,
  rows,
  surfaceController,
  visibleWindow,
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
        layout={layout}
        renderTransaction={renderTransaction}
        visibleWindow={visibleWindow}
        resolveDisplayText={(cell) => resolveMeasuredDisplay(cell).text}
      />
      <TableTotalRowOverlay
        layout={layout}
        renderTransaction={renderTransaction}
      />
      <CellEditor layout={layout} renderTransaction={renderTransaction} />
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
