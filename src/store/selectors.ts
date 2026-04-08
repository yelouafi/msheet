import { useRef } from "react";
import { useSpreadsheetStore } from "./spreadsheet-store";
import { cellKey } from "../engine/core/cell-address";
import type { CellCoord, CellData, CellFormat } from "../engine/core/types";
import { getFormulaExpression } from "../engine/formula/input";
import { extractFormulaRefs, FormulaRef } from "../engine/formula/ref-highlight";
import { getMergeBounds, getMergeInfo, normalizeBounds } from "../engine/merge-model";

export interface CellMergeState {
  anchor: CellCoord;
  isAnchor: boolean;
  isCovered: boolean;
  rowSpan: number;
  colSpan: number;
}

function areFormatsEqual(a?: CellFormat, b?: CellFormat): boolean {
  return (
    a?.bold === b?.bold &&
    a?.italic === b?.italic &&
    a?.textColor === b?.textColor &&
    a?.bgColor === b?.bgColor &&
    a?.align === b?.align &&
    a?.numberFormat === b?.numberFormat &&
    a?.borderTop === b?.borderTop &&
    a?.borderRight === b?.borderRight &&
    a?.borderBottom === b?.borderBottom &&
    a?.borderLeft === b?.borderLeft
  );
}

function cloneCellData(cell: CellData | undefined): CellData | undefined {
  if (!cell) return undefined;
  return {
    ...cell,
    format: cell.format ? { ...cell.format } : undefined,
  };
}

export function useCellData(row: number, col: number): CellData | undefined {
  const prevRef = useRef<CellData | undefined>(undefined);
  return useSpreadsheetStore((s) => {
    const sheet = s.sheets[s.activeSheetId];
    const anchor = getMergeInfo(sheet, { row, col })?.anchor ?? { row, col };
    const cell = sheet?.cells[cellKey(anchor.row, anchor.col)];
    const prev = prevRef.current;

    if (
      prev &&
      cell &&
      prev.input === cell.input &&
      prev.value === cell.value &&
      areFormatsEqual(prev.format, cell.format)
    ) {
      return prev;
    }

    if (!prev && !cell) return prev;

    const next = cloneCellData(cell);
    prevRef.current = next;
    return next;
  });
}

export function useCellMergeState(row: number, col: number): CellMergeState {
  const prevRef = useRef<CellMergeState | null>(null);
  return useSpreadsheetStore((s) => {
    const sheet = s.sheets[s.activeSheetId];
    const info = getMergeInfo(sheet, { row, col });
    const next = !info
      ? {
          anchor: { row, col },
          isAnchor: true,
          isCovered: false,
          rowSpan: 1,
          colSpan: 1,
        }
      : {
          anchor: info.anchor,
          isAnchor: info.isAnchor,
          isCovered: !info.isAnchor,
          rowSpan: normalizeBounds(info.region).bottomRight.row - normalizeBounds(info.region).topLeft.row + 1,
          colSpan: normalizeBounds(info.region).bottomRight.col - normalizeBounds(info.region).topLeft.col + 1,
        };

    const prev = prevRef.current;
    if (
      prev &&
      prev.anchor.row === next.anchor.row &&
      prev.anchor.col === next.anchor.col &&
      prev.isAnchor === next.isAnchor &&
      prev.isCovered === next.isCovered &&
      prev.rowSpan === next.rowSpan &&
      prev.colSpan === next.colSpan
    ) {
      return prev;
    }

    prevRef.current = next;
    return next;
  });
}

export function useIsActiveCell(row: number, col: number): boolean {
  return useSpreadsheetStore(
    (s) => s.selection.activeCell.row === row && s.selection.activeCell.col === col,
  );
}

export function useIsSelected(row: number, col: number): boolean {
  return useSpreadsheetStore((s) => {
    const sheet = s.sheets[s.activeSheetId];
    const bounds = getMergeBounds(sheet, { row, col });
    return s.selection.ranges.some((range) => {
      const selection = normalizeBounds(range);
      return (
        bounds.topLeft.row >= selection.topLeft.row &&
        bounds.bottomRight.row <= selection.bottomRight.row &&
        bounds.topLeft.col >= selection.topLeft.col &&
        bounds.bottomRight.col <= selection.bottomRight.col
      );
    });
  });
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
    const sheet = s.sheets[s.activeSheetId];
    const merge = getMergeInfo(sheet, { row, col });
    if (merge && !merge.isAnchor) return 0;

    const bounds = getMergeBounds(sheet, { row, col });
    const selection = normalizeBounds(range);
    const inRange =
      bounds.topLeft.row >= selection.topLeft.row &&
      bounds.bottomRight.row <= selection.bottomRight.row &&
      bounds.topLeft.col >= selection.topLeft.col &&
      bounds.bottomRight.col <= selection.bottomRight.col;
    if (!inRange) return 0;

    let edge = IN_RANGE;
    if (bounds.topLeft.row === selection.topLeft.row) edge |= EDGE_TOP;
    if (bounds.bottomRight.row === selection.bottomRight.row) edge |= EDGE_BOTTOM;
    if (bounds.topLeft.col === selection.topLeft.col) edge |= EDGE_LEFT;
    if (bounds.bottomRight.col === selection.bottomRight.col) edge |= EDGE_RIGHT;
    return edge;
  });
}
