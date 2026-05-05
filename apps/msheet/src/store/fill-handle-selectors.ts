import { useRef } from "react";
import { session } from "./spreadsheet-runtime";
import { useSpreadsheetStore } from "./spreadsheet-store";
import type { CellCoord, CellData } from "@msheet/session";

type SpillAnchorState = Extract<NonNullable<CellData["spill"]>, { kind: "anchor" }>;

export interface SelectionSpillAnchor {
  coord: CellCoord;
  state: SpillAnchorState;
}

function areCellCoordsEqual(left: CellCoord, right: CellCoord): boolean {
  return left.row === right.row && left.col === right.col;
}

export function useSelectionSpillAnchor(): SelectionSpillAnchor | null {
  const prevRef = useRef<SelectionSpillAnchor | null>(null);
  return useSpreadsheetStore((s) => {
    const activeCellData = session.getStoredCellData(
      s.selection.activeCell.row,
      s.selection.activeCell.col,
    );
    const spillAnchorCoord = activeCellData?.spill?.kind === "anchor"
      ? s.selection.activeCell
      : activeCellData?.spill?.kind === "child"
        ? activeCellData.spill.anchor
        : null;
    if (!spillAnchorCoord) {
      if (prevRef.current !== null) {
        prevRef.current = null;
      }
      return null;
    }

    const spillAnchorCell = spillAnchorCoord === s.selection.activeCell
      ? activeCellData
      : session.getStoredCellData(spillAnchorCoord.row, spillAnchorCoord.col);
    const spillAnchorData = spillAnchorCell?.spill?.kind === "anchor"
      ? spillAnchorCell.spill
      : null;
    if (!spillAnchorData) {
      if (prevRef.current !== null) {
        prevRef.current = null;
      }
      return null;
    }

    const previous = prevRef.current;
    if (
      previous &&
      areCellCoordsEqual(previous.coord, spillAnchorCoord) &&
      previous.state === spillAnchorData
    ) {
      return previous;
    }

    const next = {
      coord: { ...spillAnchorCoord },
      state: spillAnchorData,
    };
    prevRef.current = next;
    return next;
  });
}
