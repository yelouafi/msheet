import { useFormulaRefs } from "../store/selectors";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import type { CellCoord } from "../engine/core/types";
import {
  getBoundsLayoutRect,
  type GridLayoutMetrics,
} from "../engine/layout";
import {
  getCenteredStrokeFrameRect,
  rectToStyle,
} from "./layout/sheet-layout";

interface RefHighlightOverlayProps {
  layout: GridLayoutMetrics;
}

/**
 * Renders colored dashed borders on cells referenced by the formula being edited.
 */
export function RefHighlightOverlay({ layout }: RefHighlightOverlayProps) {
  const formulaRefs = useFormulaRefs();
  const activeSheetId = useSpreadsheetStore((s) => s.activeSheetId);
  const editingSheetId = useSpreadsheetStore((s) => s.editingSheetId);
  const sheets = useSpreadsheetStore((s) => s.sheets);

  if (formulaRefs.length === 0) return null;

  const sheet = sheets[activeSheetId];
  // Determine the active sheet's name so we can match cross-sheet refs
  const activeSheetName = sheet?.name;
  // The editing sheet name — refs without a sheet qualifier belong to this sheet
  const editingSheetName = editingSheetId ? sheets[editingSheetId]?.name : activeSheetName;

  function getRect(cells: CellCoord[]) {
    if (cells.length === 0) return null;
    let minRow = Infinity, maxRow = -Infinity, minCol = Infinity, maxCol = -Infinity;
    for (const c of cells) {
      minRow = Math.min(minRow, c.row);
      maxRow = Math.max(maxRow, c.row);
      minCol = Math.min(minCol, c.col);
      maxCol = Math.max(maxCol, c.col);
    }

    return getBoundsLayoutRect(layout, {
      topLeft: { row: minRow, col: minCol },
      bottomRight: { row: maxRow, col: maxCol },
    });
  }

  return (
    <>
      {formulaRefs.map((ref, i) => {
        // Only show highlights for refs that belong to the currently viewed sheet
        const refSheetName = ref.sheet ?? editingSheetName;
        if (refSheetName !== activeSheetName) return null;
        const rect = getRect(ref.cells);
        if (!rect) return null;
        const frame = getCenteredStrokeFrameRect(rect, 2);
        return (
          <div
            key={i}
            className="absolute pointer-events-none z-[5]"
            style={{
              ...rectToStyle(frame),
              border: `2px dashed ${ref.color}`,
              borderRadius: "1px",
            }}
          />
        );
      })}
    </>
  );
}
