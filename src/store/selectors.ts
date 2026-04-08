import { useRef } from "react";
import { useSpreadsheetStore } from "./spreadsheet-store";
import { cellKey } from "../engine/core/cell-address";
import { isCellInRange } from "../engine/selection/selection-model";
import type { CellData } from "../engine/core/types";
import { getFormulaExpression } from "../engine/formula/input";
import { extractFormulaRefs, FormulaRef } from "../engine/formula/ref-highlight";


export function useCellData(row: number, col: number): CellData | undefined {
  return useSpreadsheetStore((s) => {
    const sheet = s.sheets[s.activeSheetId];
    return sheet?.cells[cellKey(row, col)];
  });
}

export function useIsActiveCell(row: number, col: number): boolean {
  return useSpreadsheetStore(
    (s) => s.selection.activeCell.row === row && s.selection.activeCell.col === col,
  );
}

export function useIsSelected(row: number, col: number): boolean {
  return useSpreadsheetStore((s) =>
    s.selection.ranges.some((range) => isCellInRange(range, row, col)),
  );
}

export function useActiveSheetId(): string {
  return useSpreadsheetStore((s) => s.activeSheetId);
}

export function useSheetNames(): { id: string; name: string }[] {
  const prevRef = useRef<{ id: string; name: string }[]>([]);
  return useSpreadsheetStore((s) => {
    const next = s.sheetOrder.map((id) => ({ id, name: s.sheets[id].name }));
    const prev = prevRef.current;
    // Shallow compare arrays of {id, name}
    if (
      prev.length === next.length &&
      prev.every((p, i) => p.id === next[i].id && p.name === next[i].name)
    ) {
      return prev;
    }
    prevRef.current = next;
    return next;
  });
}

export function useColumnWidth(col: number): number {
  return useSpreadsheetStore((s) => {
    const sheet = s.sheets[s.activeSheetId];
    return sheet?.columnWidths[col] ?? 100;
  });
}

export function useRowHeight(row: number): number {
  return useSpreadsheetStore((s) => {
    const sheet = s.sheets[s.activeSheetId];
    return sheet?.rowHeights[row] ?? 24;
  });
}

export function useEditingCell() {
  return useSpreadsheetStore((s) => s.editingCell);
}

export function useEditValue() {
  return useSpreadsheetStore((s) => s.editValue);
}

/** Returns formula refs when editing a formula, memoized by editValue */
export function useFormulaRefs(): FormulaRef[] {
  const editValue = useSpreadsheetStore((s) => s.editValue);
  const editingCell = useSpreadsheetStore((s) => s.editingCell);
  const prevRef = useRef<{ value: string; refs: FormulaRef[] }>({ value: "", refs: [] });
  const formula = getFormulaExpression(editValue);

  if (!editingCell || formula === null) {
    if (prevRef.current.refs.length > 0) {
      prevRef.current = { value: "", refs: [] };
    }
    return prevRef.current.refs;
  }

  if (formula === prevRef.current.value) return prevRef.current.refs;
  const refs = extractFormulaRefs(formula);
  prevRef.current = { value: formula, refs };
  return refs;
}

// Encodes edge info as a bitmask: top=1, bottom=2, left=4, right=8, in_range=16
export const EDGE_TOP = 1;
export const EDGE_BOTTOM = 2;
export const EDGE_LEFT = 4;
export const EDGE_RIGHT = 8;
export const IN_RANGE = 16;

export function useSelectionEdge(row: number, col: number): number {
  return useSpreadsheetStore((s) => {
    const range = s.selection.ranges[s.selection.ranges.length - 1];
    if (!range) return 0;
    const minRow = Math.min(range.start.row, range.end.row);
    const maxRow = Math.max(range.start.row, range.end.row);
    const minCol = Math.min(range.start.col, range.end.col);
    const maxCol = Math.max(range.start.col, range.end.col);
    const inRange = row >= minRow && row <= maxRow && col >= minCol && col <= maxCol;
    if (!inRange) return 0;
    let edge = IN_RANGE;
    if (row === minRow) edge |= EDGE_TOP;
    if (row === maxRow) edge |= EDGE_BOTTOM;
    if (col === minCol) edge |= EDGE_LEFT;
    if (col === maxCol) edge |= EDGE_RIGHT;
    return edge;
  });
}
