import { memo } from "react";
import {
  getBoundsSideLayoutRect,
  type GridLayoutMetrics,
  type GridWindow,
} from "@msheet/workbook/layout";
import type { BorderSide } from "@msheet/workbook/formatting";
import type { RectBounds } from "@msheet/workbook/merge-model";
import { useCellMergeState } from "../store/selectors";
import { coverGridSeamStrokeRect, rectToStyle, snapThinStrokeRect } from "./layout/sheet-layout";

const GRID_STROKE_COLOR = "#e5e7eb";
const GRID_STROKE_WIDTH = 1;

export interface RenderedGridCell {
  row: number;
  col: number;
}

interface GridStrokeOverlayProps {
  cells: RenderedGridCell[];
  layout: GridLayoutMetrics;
  window: GridWindow;
}

function getGridStrokeKey(bounds: RectBounds, side: BorderSide): string {
  const rowSpan = bounds.bottomRight.row - bounds.topLeft.row + 1;
  const colSpan = bounds.bottomRight.col - bounds.topLeft.col + 1;

  switch (side) {
    case "top":
      return `h:${bounds.topLeft.row}:${bounds.topLeft.col}:${colSpan}`;
    case "right":
      return `v:${bounds.bottomRight.col + 1}:${bounds.topLeft.row}:${rowSpan}`;
    case "bottom":
      return `h:${bounds.bottomRight.row + 1}:${bounds.topLeft.col}:${colSpan}`;
    case "left":
      return `v:${bounds.topLeft.col}:${bounds.topLeft.row}:${rowSpan}`;
  }
}

const GridStrokeCell = memo(function GridStrokeCell({
  layout,
  row,
  col,
  window,
}: {
  layout: GridLayoutMetrics;
  row: number;
  col: number;
  window: GridWindow;
}) {
  const merge = useCellMergeState(row, col);
  if (merge.isCovered) return null;

  const bounds = {
    topLeft: { row, col },
    bottomRight: {
      row: row + merge.rowSpan - 1,
      col: col + merge.colSpan - 1,
    },
  };

  const visibleSides = [
    bounds.topLeft.row === window.rowStart ? "top" : null,
    "right",
    "bottom",
    bounds.topLeft.col === window.colStart ? "left" : null,
  ].filter((side): side is BorderSide => side !== null);

  return (
    <>
      {visibleSides.map((side) => {
        const rect = getBoundsSideLayoutRect(layout, bounds, side, GRID_STROKE_WIDTH);
        if (!rect) return null;
        const axis = side === "top" || side === "bottom" ? "horizontal" : "vertical";
        const snappedRect = snapThinStrokeRect(coverGridSeamStrokeRect(rect, axis), axis);

        return (
          <div
            key={getGridStrokeKey(bounds, side)}
            data-grid-stroke-key={getGridStrokeKey(bounds, side)}
            className="absolute"
            style={{
              ...rectToStyle(snappedRect),
              backgroundColor: GRID_STROKE_COLOR,
            }}
          />
        );
      })}
    </>
  );
});

export const GridStrokeOverlay = memo(function GridStrokeOverlay({
  cells,
  layout,
  window,
}: GridStrokeOverlayProps) {
  return (
    <div
      data-testid="grid-stroke-overlay"
      aria-hidden="true"
      className="pointer-events-none absolute inset-0 z-[2] overflow-visible"
    >
      {cells.map(({ row, col }) => (
        <GridStrokeCell
          key={`${row},${col}`}
          layout={layout}
          row={row}
          col={col}
          window={window}
        />
      ))}
    </div>
  );
});
