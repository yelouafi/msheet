import { useFormulaRefs } from "../store/selectors";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import { DEFAULT_COL_WIDTH, DEFAULT_ROW_HEIGHT } from "../engine/config";
import type { CellCoord } from "../engine/core/types";

/**
 * Renders colored dashed borders on cells referenced by the formula being edited.
 */
export function RefHighlightOverlay() {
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

  function getRect(cells: CellCoord[]): { left: number; top: number; width: number; height: number } | null {
    if (cells.length === 0) return null;
    let minRow = Infinity, maxRow = -Infinity, minCol = Infinity, maxCol = -Infinity;
    for (const c of cells) {
      minRow = Math.min(minRow, c.row);
      maxRow = Math.max(maxRow, c.row);
      minCol = Math.min(minCol, c.col);
      maxCol = Math.max(maxCol, c.col);
    }

    let left = 0;
    for (let c = 0; c < minCol; c++) left += sheet.columnWidths[c] ?? DEFAULT_COL_WIDTH;
    let top = 0;
    for (let r = 0; r < minRow; r++) top += sheet.rowHeights[r] ?? DEFAULT_ROW_HEIGHT;
    let width = 0;
    for (let c = minCol; c <= maxCol; c++) width += sheet.columnWidths[c] ?? DEFAULT_COL_WIDTH;
    let height = 0;
    for (let r = minRow; r <= maxRow; r++) height += sheet.rowHeights[r] ?? DEFAULT_ROW_HEIGHT;

    return { left, top, width, height };
  }

  return (
    <>
      {formulaRefs.map((ref, i) => {
        // Only show highlights for refs that belong to the currently viewed sheet
        const refSheetName = ref.sheet ?? editingSheetName;
        if (refSheetName !== activeSheetName) return null;
        const rect = getRect(ref.cells);
        if (!rect) return null;
        return (
          <div
            key={i}
            className="absolute pointer-events-none z-[5]"
            style={{
              left: `${rect.left}px`,
              top: `${rect.top}px`,
              width: `${rect.width}px`,
              height: `${rect.height}px`,
              border: `2px dashed ${ref.color}`,
              borderRadius: "1px",
            }}
          />
        );
      })}
    </>
  );
}
