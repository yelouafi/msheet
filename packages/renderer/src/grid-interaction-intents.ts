import {
  isCoordInBounds,
  normalizeBounds,
} from "@msheet/core/bounds";
import type {
  CellCoord,
  SelectionState,
} from "@msheet/core/types";
import type { GridHeaderHit } from "./header-hit-testing";

export type GridBodyContextMenuKind = "cell" | "row" | "column";

export interface GridBodyContextMenuTarget {
  coord: CellCoord;
  kind: GridBodyContextMenuKind;
  selected: boolean;
}

export type GridHeaderMouseDownIntent =
  | { kind: "select-all" }
  | { col: number; kind: "resize-column"; startWidth: number }
  | { kind: "resize-row"; row: number; startHeight: number }
  | { additive: boolean; col: number; kind: "select-column"; shift: boolean }
  | { additive: boolean; kind: "select-row"; row: number; shift: boolean };

export type GridHeaderDoubleClickIntent =
  | { col: number; kind: "autofit-column" }
  | { kind: "autofit-row"; row: number };

export type GridHeaderContextMenuIntent =
  | { col: number; kind: "column" }
  | { kind: "row"; row: number };

export function isGridSelectionWholeRow(
  selection: SelectionState,
  row: number,
  cols: number,
): boolean {
  return selection.ranges.some((range) => {
    const bounds = normalizeBounds(range);
    return (
      bounds.topLeft.col === 0
      && bounds.bottomRight.col === cols - 1
      && row >= bounds.topLeft.row
      && row <= bounds.bottomRight.row
    );
  });
}

export function isGridSelectionWholeColumn(
  selection: SelectionState,
  col: number,
  rows: number,
): boolean {
  return selection.ranges.some((range) => {
    const bounds = normalizeBounds(range);
    return (
      bounds.topLeft.row === 0
      && bounds.bottomRight.row === rows - 1
      && col >= bounds.topLeft.col
      && col <= bounds.bottomRight.col
    );
  });
}

export function isGridSelectionCellSelected(
  selection: SelectionState,
  coord: CellCoord,
): boolean {
  return selection.ranges.some((range) => isCoordInBounds(normalizeBounds(range), coord));
}

export function resolveGridBodyContextMenuTarget({
  cols,
  coord,
  rows,
  selection,
}: {
  cols: number;
  coord: CellCoord;
  rows: number;
  selection: SelectionState;
}): GridBodyContextMenuTarget {
  const wholeRowSelected = isGridSelectionWholeRow(selection, coord.row, cols);
  const wholeColumnSelected = isGridSelectionWholeColumn(selection, coord.col, rows);

  if (wholeRowSelected && !wholeColumnSelected) {
    return {
      coord,
      kind: "row",
      selected: true,
    };
  }

  if (wholeColumnSelected && !wholeRowSelected) {
    return {
      coord,
      kind: "column",
      selected: true,
    };
  }

  return {
    coord,
    kind: "cell",
    selected: isGridSelectionCellSelected(selection, coord),
  };
}

export function resolveGridHeaderCursor(hit: GridHeaderHit | null): "col-resize" | "row-resize" | null {
  if (hit?.kind === "column" && hit.resizeCol !== null) return "col-resize";
  if (hit?.kind === "row" && hit.resizeRow !== null) return "row-resize";
  return null;
}

export function resolveGridHeaderMouseDownIntent({
  additive,
  hit,
  shift,
}: {
  additive: boolean;
  hit: GridHeaderHit;
  shift: boolean;
}): GridHeaderMouseDownIntent {
  if (hit.kind === "corner") {
    return { kind: "select-all" };
  }

  if (hit.kind === "column") {
    if (hit.resizeCol !== null) {
      return {
        col: hit.resizeCol,
        kind: "resize-column",
        startWidth: hit.resizeWidth,
      };
    }

    return {
      additive,
      col: hit.col,
      kind: "select-column",
      shift,
    };
  }

  if (hit.resizeRow !== null) {
    return {
      kind: "resize-row",
      row: hit.resizeRow,
      startHeight: hit.resizeHeight,
    };
  }

  return {
    additive,
    kind: "select-row",
    row: hit.row,
    shift,
  };
}

export function resolveGridHeaderDoubleClickIntent(
  hit: GridHeaderHit | null,
): GridHeaderDoubleClickIntent | null {
  if (hit?.kind === "column" && hit.resizeCol !== null) {
    return {
      col: hit.resizeCol,
      kind: "autofit-column",
    };
  }

  if (hit?.kind === "row" && hit.resizeRow !== null) {
    return {
      kind: "autofit-row",
      row: hit.resizeRow,
    };
  }

  return null;
}

export function resolveGridHeaderContextMenuIntent(
  hit: GridHeaderHit | null,
): GridHeaderContextMenuIntent | null {
  if (hit?.kind === "column") {
    return {
      col: hit.col,
      kind: "column",
    };
  }

  if (hit?.kind === "row") {
    return {
      kind: "row",
      row: hit.row,
    };
  }

  return null;
}
