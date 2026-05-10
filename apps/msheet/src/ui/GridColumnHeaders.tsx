import { memo } from "react";
import type { FreezePaneMetrics } from "./freeze-pane-layout";
import { COL_HEADER_HEIGHT, ROW_HEADER_WIDTH } from "./layout/grid-constants";
import type { GridLayoutMetrics } from "./spreadsheet-ui-layout";

interface GridColumnHeadersProps {
  freeze: FreezePaneMetrics;
  layout: GridLayoutMetrics;
}

export const GridColumnHeaders = memo(function GridColumnHeaders({
  freeze,
  layout,
}: GridColumnHeadersProps) {
  return (
    <div
      data-testid="column-header-row"
      className="sticky top-0 z-40 pointer-events-none"
      style={{
        height: `${COL_HEADER_HEIGHT}px`,
        marginLeft: `${ROW_HEADER_WIDTH}px`,
        width: `${layout.width + freeze.width}px`,
      }}
    />
  );
});
