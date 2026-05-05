import { useRef } from "react";
import { session } from "./spreadsheet-runtime";
import { useSpreadsheetStore } from "./spreadsheet-store";
import type { CellCoord, CellData, RectBounds } from "@msheet/session";

function areCellCoordsEqual(left: CellCoord, right: CellCoord): boolean {
  return left.row === right.row && left.col === right.col;
}

function areRectBoundsEqual(left: RectBounds, right: RectBounds): boolean {
  return (
    areCellCoordsEqual(left.topLeft, right.topLeft) &&
    areCellCoordsEqual(left.bottomRight, right.bottomRight)
  );
}

export function useVisibleEditingCellMergeBounds(): RectBounds | null {
  const prevRef = useRef<RectBounds | null>(null);
  return useSpreadsheetStore((s) => {
    if (!s.editingCell || s.activeSheetId !== s.editingSheetId) {
      if (prevRef.current !== null) {
        prevRef.current = null;
      }
      return null;
    }

    const next = session.getCellMergeBounds(s.editingCell.row, s.editingCell.col);
    if (prevRef.current && areRectBoundsEqual(prevRef.current, next)) {
      return prevRef.current;
    }
    prevRef.current = next;
    return next;
  });
}

export function useVisibleEditingCellData(): CellData | undefined {
  const prevRef = useRef<CellData | undefined>(undefined);
  return useSpreadsheetStore((s) => {
    if (!s.editingCell || s.activeSheetId !== s.editingSheetId) {
      if (prevRef.current !== undefined) {
        prevRef.current = undefined;
      }
      return undefined;
    }

    const next = session.getStableEffectiveCellData(
      s.editingCell.row,
      s.editingCell.col,
      prevRef.current,
    );
    prevRef.current = next;
    return next;
  });
}
