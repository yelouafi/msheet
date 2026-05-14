import { memo, useCallback } from "react";
import { CellEditor } from "./CellEditor";
import { FilterHeaderOverlay } from "./FilterHeaderOverlay";
import { GridContextMenuLayer } from "./GridContextMenuLayer";
import { TableTotalRowOverlay } from "./TableTotalRowOverlay";
import type { GridContextMenuState } from "./grid-context-menu-types";
import {
  type GridInteractionLayerHostModel,
  type GridWindowModel,
} from "./spreadsheet-ui-renderer";
import type {
  CellDisplayResolver,
  FilterCellDisplayResolver,
} from "./spreadsheet-ui-session";
import type { GridLayoutMetrics } from "./spreadsheet-ui-layout";
import { useGridSheetOverlayModel } from "./use-grid-sheet-overlay-model";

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
  const resolveFilterDisplayText = useCallback<FilterCellDisplayResolver>(
    (cell) => resolveMeasuredDisplay(cell).text,
    [resolveMeasuredDisplay],
  );
  const sheetOverlay = useGridSheetOverlayModel({
    gridWindow,
    layout,
    resolveDisplayText: resolveFilterDisplayText,
  });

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
