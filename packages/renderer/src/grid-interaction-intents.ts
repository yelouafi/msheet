import {
  areBoundsEqual,
  isCoordInBounds,
  normalizeBounds,
} from "@msheet/core/bounds";
import type {
  CellCoord,
  SelectionState,
} from "@msheet/core/types";
import type { GridReadTable } from "./grid-read-types";
import type { GridInteractionBodyOverlayHit } from "./grid-interaction-hit-testing";
import type { GridHeaderHit } from "./header-hit-testing";
import type {
  TableSelectionHit,
  TableSelectionHitKind,
} from "./table-selection-hit-testing";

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

export type GridBodyOverlayPointerDownIntent =
  | { kind: "fill-drag" }
  | { kind: "table-resize-drag"; table: GridReadTable };

export interface GridTableSelectionPointerDownIntent {
  cursor: string;
  hit: TableSelectionHit;
  kind: "select-table-range";
}

export const GRID_TABLE_COLUMN_SELECTION_CURSOR =
  `url("data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' width='18' height='18' viewBox='0 0 18 18'%3E%3Cpath d='M9 14 4 7h10z' fill='%23111111'/%3E%3C/svg%3E") 9 9, default`;

export const GRID_TABLE_ROW_SELECTION_CURSOR =
  `url("data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' width='18' height='18' viewBox='0 0 18 18'%3E%3Cpath d='M14 9 7 4v10z' fill='%23111111'/%3E%3C/svg%3E") 9 9, default`;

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

export function resolveGridBodyOverlayCursor(hit: GridInteractionBodyOverlayHit | null): string | null {
  return hit?.cursor ?? null;
}

export function resolveGridBodyOverlayPointerDownIntent(
  hit: GridInteractionBodyOverlayHit | null,
): GridBodyOverlayPointerDownIntent | null {
  if (!hit) return null;

  if (hit.kind === "table-resize") {
    return {
      kind: "table-resize-drag",
      table: hit.table,
    };
  }

  return { kind: "fill-drag" };
}

export function resolveGridTableSelectionCursor(hit: TableSelectionHit | null): string | null {
  if (!hit) return null;
  return getGridTableSelectionCursor(hit.kind);
}

export function shouldResolveGridFullTableSelectionHit(hit: TableSelectionHit): boolean {
  return hit.kind === "column" || hit.kind === "table";
}

export function resolveGridTableSelectionPointerDownIntent({
  dataHit,
  detail,
  fullHit,
  selection,
}: {
  dataHit: TableSelectionHit | null;
  detail: number;
  fullHit: TableSelectionHit | null;
  selection: SelectionState;
}): GridTableSelectionPointerDownIntent | null {
  if (!dataHit) return null;

  const hit = (
    detail >= 2
    || shouldPromoteToFullTableSelection(dataHit, fullHit, selection)
  )
    ? fullHit ?? dataHit
    : dataHit;

  return {
    cursor: getGridTableSelectionCursor(hit.kind),
    hit,
    kind: "select-table-range",
  };
}

function getGridTableSelectionCursor(kind: TableSelectionHitKind): string {
  if (kind === "column") return GRID_TABLE_COLUMN_SELECTION_CURSOR;
  if (kind === "row") return GRID_TABLE_ROW_SELECTION_CURSOR;
  return "cell";
}

function shouldPromoteToFullTableSelection(
  dataHit: TableSelectionHit,
  fullHit: TableSelectionHit | null,
  selection: SelectionState,
): boolean {
  if (!fullHit || dataHit.includeHeaders) return false;
  if (!shouldResolveGridFullTableSelectionHit(dataHit)) return false;

  if (selection.ranges.length !== 1) return false;

  return areBoundsEqual(
    normalizeBounds(selection.ranges[0]!),
    normalizeBounds(dataHit.bounds),
  );
}
