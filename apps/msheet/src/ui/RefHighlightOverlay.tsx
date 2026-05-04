import type { CSSProperties } from "react";
import { useFormulaRefs } from "../store/selectors";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import {
  getBoundsLayoutRect,
  getBoundsSideLayoutRect,
  type GridLayoutMetrics,
  type LayoutRect,
} from "./spreadsheet-ui-layout";
import { coverGridSeamStrokeRect, rectToStyle } from "./layout/sheet-layout";
import type { CellCoord } from "./spreadsheet-ui-session";

interface RefHighlightOverlayProps {
  layout: GridLayoutMetrics;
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
export function RefHighlightOverlay({ layout }: RefHighlightOverlayProps) {
  const cellFormulaRefs = useFormulaRefs();
  const conditionalFormatInputRefs = useSpreadsheetStore((s) => s.conditionalFormatInputRefs);
  const activeSheetId = useSpreadsheetStore((s) => s.activeSheetId);
  const editingSheetId = useSpreadsheetStore((s) => s.editingSheetId);
  const sheets = useSpreadsheetStore((s) => s.sheets);
  const formulaRefs = cellFormulaRefs.length > 0
    ? cellFormulaRefs
    : conditionalFormatInputRefs;

  if (formulaRefs.length === 0) return null;

  const sheet = sheets[activeSheetId];
  // Determine the active sheet's name so we can match cross-sheet refs
  const activeSheetName = sheet?.name;
  // The editing sheet name — refs without a sheet qualifier belong to this sheet
  const editingSheetName = editingSheetId ? sheets[editingSheetId]?.name : activeSheetName;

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
        const sides = {
          top: getBoundsSideLayoutRect(layout, bounds, "top", REF_HIGHLIGHT_WIDTH),
          right: getBoundsSideLayoutRect(layout, bounds, "right", REF_HIGHLIGHT_WIDTH),
          bottom: getBoundsSideLayoutRect(layout, bounds, "bottom", REF_HIGHLIGHT_WIDTH),
          left: getBoundsSideLayoutRect(layout, bounds, "left", REF_HIGHLIGHT_WIDTH),
        };

        return (
          <div
            key={i}
            data-formula-ref-index={i}
            className="absolute pointer-events-none z-[5] overflow-visible"
            style={rectToStyle(rect)}
          >
            {sides.top ? (
              <div
                data-formula-ref-side="top"
                className="absolute"
                style={getDashedStrokeStyle(sides.top, rect, "horizontal", ref.color)}
              />
            ) : null}
            {sides.right ? (
              <div
                data-formula-ref-side="right"
                className="absolute"
                style={getDashedStrokeStyle(sides.right, rect, "vertical", ref.color)}
              />
            ) : null}
            {sides.bottom ? (
              <div
                data-formula-ref-side="bottom"
                className="absolute"
                style={getDashedStrokeStyle(sides.bottom, rect, "horizontal", ref.color)}
              />
            ) : null}
            {sides.left ? (
              <div
                data-formula-ref-side="left"
                className="absolute"
                style={getDashedStrokeStyle(sides.left, rect, "vertical", ref.color)}
              />
            ) : null}
          </div>
        );
      })}
    </>
  );
}
