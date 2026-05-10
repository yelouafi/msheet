import type { CSSProperties } from "react";
import {
  getBoundsLayoutRect,
  getBoundsSideLayoutRect,
  type GridLayoutMetrics,
  type LayoutRect,
} from "./spreadsheet-ui-layout";
import { coverGridSeamStrokeRect, rectToStyle } from "./layout/sheet-layout";
import {
  getSheetOverlayRenderGeometry,
  type GridRenderTransaction,
} from "./spreadsheet-ui-renderer";
import type { CellCoord } from "./spreadsheet-ui-session";
import { useRefHighlightOverlayStoreBridge } from "./use-ref-highlight-overlay-store-bridge";

interface RefHighlightOverlayProps {
  layout: GridLayoutMetrics;
  renderTransaction: GridRenderTransaction;
}

const REF_HIGHLIGHT_WIDTH = 2;

function buildReferenceBounds(cells: CellCoord[]) {
  if (cells.length === 0) return null;

  let minRow = Infinity;
  let maxRow = -Infinity;
  let minCol = Infinity;
  let maxCol = -Infinity;

  for (const cell of cells) {
    minRow = Math.min(minRow, cell.row);
    maxRow = Math.max(maxRow, cell.row);
    minCol = Math.min(minCol, cell.col);
    maxCol = Math.max(maxCol, cell.col);
  }

  return {
    topLeft: { row: minRow, col: minCol },
    bottomRight: { row: maxRow, col: maxCol },
  };
}

function getDashedStrokeStyle(
  sideRect: LayoutRect,
  frameRect: LayoutRect,
  axis: "horizontal" | "vertical",
  color: string,
): CSSProperties {
  const coveredRect = coverGridSeamStrokeRect(sideRect, axis);

  return {
    ...rectToStyle({
      left: coveredRect.left - frameRect.left,
      top: coveredRect.top - frameRect.top,
      width: coveredRect.width,
      height: coveredRect.height,
    }),
    backgroundImage: axis === "horizontal"
      ? `repeating-linear-gradient(90deg, ${color} 0 6px, transparent 6px 10px)`
      : `repeating-linear-gradient(180deg, ${color} 0 6px, transparent 6px 10px)`,
    backgroundRepeat: "repeat",
    animation: `${axis === "horizontal" ? "msheet-ref-ants-x" : "msheet-ref-ants-y"} 0.9s linear infinite`,
  };
}

/**
 * Renders colored dashed borders on cells referenced by the formula being edited.
 */
export function RefHighlightOverlay({ layout, renderTransaction }: RefHighlightOverlayProps) {
  const {
    activeSheetName,
    editingSheetName,
    formulaRefs,
  } = useRefHighlightOverlayStoreBridge();

  if (formulaRefs.length === 0) return null;

  return (
    <>
      {formulaRefs.map((ref, i) => {
        // Only show highlights for refs that belong to the currently viewed sheet
        const refSheetName = ref.sheet ?? editingSheetName;
        if (refSheetName !== activeSheetName) return null;
        const bounds = buildReferenceBounds(ref.cells);
        if (!bounds) return null;
        const rect = getBoundsLayoutRect(layout, bounds);
        if (!rect) return null;
        const geometry = getSheetOverlayRenderGeometry(renderTransaction, rect);
        if (!geometry) return null;
        const adjustedRect = geometry.rect;
        const sides = {
          top: adjustNullableRect(getBoundsSideLayoutRect(layout, bounds, "top", REF_HIGHLIGHT_WIDTH), renderTransaction, rect),
          right: adjustNullableRect(getBoundsSideLayoutRect(layout, bounds, "right", REF_HIGHLIGHT_WIDTH), renderTransaction, rect),
          bottom: adjustNullableRect(getBoundsSideLayoutRect(layout, bounds, "bottom", REF_HIGHLIGHT_WIDTH), renderTransaction, rect),
          left: adjustNullableRect(getBoundsSideLayoutRect(layout, bounds, "left", REF_HIGHLIGHT_WIDTH), renderTransaction, rect),
        };

        return (
          <div
            key={i}
            data-formula-ref-index={i}
            className="absolute pointer-events-none z-[5] overflow-visible"
            style={rectToStyle(adjustedRect)}
          >
            {sides.top ? (
              <div
                data-formula-ref-side="top"
                className="absolute"
                style={getDashedStrokeStyle(sides.top, adjustedRect, "horizontal", ref.color)}
              />
            ) : null}
            {sides.right ? (
              <div
                data-formula-ref-side="right"
                className="absolute"
                style={getDashedStrokeStyle(sides.right, adjustedRect, "vertical", ref.color)}
              />
            ) : null}
            {sides.bottom ? (
              <div
                data-formula-ref-side="bottom"
                className="absolute"
                style={getDashedStrokeStyle(sides.bottom, adjustedRect, "horizontal", ref.color)}
              />
            ) : null}
            {sides.left ? (
              <div
                data-formula-ref-side="left"
                className="absolute"
                style={getDashedStrokeStyle(sides.left, adjustedRect, "vertical", ref.color)}
              />
            ) : null}
          </div>
        );
      })}
    </>
  );
}

function adjustNullableRect(
  rect: LayoutRect | null,
  renderTransaction: GridRenderTransaction,
  anchorRect: LayoutRect,
): LayoutRect | null {
  return rect ? getSheetOverlayRenderGeometry(renderTransaction, rect, { anchorRect })?.rect ?? null : null;
}
