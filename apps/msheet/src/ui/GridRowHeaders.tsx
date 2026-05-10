import { memo } from "react";
import type { FreezePaneMetrics } from "./freeze-pane-layout";
import { ROW_HEADER_WIDTH } from "./layout/grid-constants";
import type { GridLayoutMetrics } from "./spreadsheet-ui-layout";

interface GridRowHeadersProps {
  freeze: FreezePaneMetrics;
  layout: GridLayoutMetrics;
}

export const GridRowHeaders = memo(function GridRowHeaders({
  freeze,
  layout,
}: GridRowHeadersProps) {
  return (
    <div
      data-testid="row-header-column"
      className="sticky left-0 z-30 shrink-0 pointer-events-none"
      style={{
        width: `${ROW_HEADER_WIDTH}px`,
        height: `${layout.height + freeze.height}px`,
      }}
    />
  );
});
