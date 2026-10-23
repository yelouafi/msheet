import {
  normalizeBounds,
  type RectBounds,
} from "@msheet/core/bounds";
import {
  getSpreadsheetTableVisibleBounds,
} from "@msheet/core/tables";
import type {
  CellCoord,
  SpreadsheetTable,
} from "@msheet/core/types";
import type { GridReadTable } from "./grid-read-types";
import {
  getBoundsLayoutRect,
  type GridLayoutMetrics,
  type LayoutRect,
} from "@msheet/grid-layout";
import type {
  GridDragLifecycleController,
} from "./grid-drag-lifecycle";
import type { SheetPoint } from "./transaction";

export const TABLE_RESIZE_HANDLE_BORDER = "#ffffff";
// The chrome accent: --color-accent (Tailwind blue-600) in apps/msheet/src/index.css (docs/ui-shell.md: one accent color).
export const TABLE_RESIZE_HANDLE_FILL = "#155dfc";
export const TABLE_RESIZE_HANDLE_SIZE = 9;
export const TABLE_RESIZE_PREVIEW_COLOR = "#155dfc";
export const TABLE_RESIZE_PREVIEW_WIDTH = 2;

export interface TableResizePreview {
  tableId: string;
  bounds: RectBounds;
}

export interface TableResizeDragModel {
  initialBounds: RectBounds;
  preview: TableResizePreview;
  tableId: string;
}

export interface TableResizeDragModelUpdateInput {
  layout: GridLayoutMetrics;
  model: TableResizeDragModel;
  sheetPoint: SheetPoint | null;
}

export interface TableResizeDragControllerInput {
  layout: GridLayoutMetrics;
  table: GridReadTable;
}

export interface TableResizeDragCommitIntent {
  kind: "commit-table-resize";
  preview: TableResizePreview;
}

export type TableResizeDragController = GridDragLifecycleController<
  TableResizeDragModel,
  SheetPoint,
  TableResizePreview,
  TableResizeDragCommitIntent
>;

export function getTableBounds(table: GridReadTable): RectBounds {
  return normalizeBounds(table.range);
}

export function createTableResizeDragController({
  layout,
  table,
}: TableResizeDragControllerInput): TableResizeDragController {
  return {
    getPreview: (model) => model?.preview ?? null,
    start: () => createTableResizeDragModel(table),
    stop: ({ commit, model, target }) => {
      const nextModel = updateTableResizeDragModel({
        layout,
        model,
        sheetPoint: target,
      });
      return {
        intent: commit
          ? {
              kind: "commit-table-resize",
              preview: nextModel.preview,
            }
          : null,
        model: null,
      };
    },
    update: ({ model, target }) => updateTableResizeDragModel({
      layout,
      model,
      sheetPoint: target,
    }),
  };
}

export function createTableResizeDragModel(table: GridReadTable): TableResizeDragModel {
  const initialBounds = getTableBounds(table);
  return {
    initialBounds,
    preview: {
      tableId: table.id,
      bounds: initialBounds,
    },
    tableId: table.id,
  };
}

export function updateTableResizeDragModel({
  layout,
  model,
  sheetPoint,
}: TableResizeDragModelUpdateInput): TableResizeDragModel {
  if (!sheetPoint) return model;

  return {
    ...model,
    preview: {
      tableId: model.tableId,
      bounds: getTableResizeBoundsForSheetPoint(
        layout,
        model.initialBounds,
        sheetPoint.x,
        sheetPoint.y,
      ),
    },
  };
}

export function getTableResizeFrameBounds(
  table: GridReadTable,
  bounds: RectBounds,
): RectBounds {
  const normalizedBounds = normalizeBounds(bounds);
  const tableBounds = getTableBounds(table);
  const visibleBounds = getSpreadsheetTableVisibleBounds(table as SpreadsheetTable);
  if (!visibleBounds || visibleBounds.topLeft.row <= tableBounds.topLeft.row) {
    return normalizedBounds;
  }

  return {
    topLeft: {
      ...normalizedBounds.topLeft,
      row: Math.min(
        normalizedBounds.bottomRight.row,
        normalizedBounds.topLeft.row + (visibleBounds.topLeft.row - tableBounds.topLeft.row),
      ),
    },
    bottomRight: { ...normalizedBounds.bottomRight },
  };
}

export function getTableResizeBounds(
  table: GridReadTable,
  target: CellCoord,
): RectBounds {
  const bounds = getTableBounds(table);
  return {
    topLeft: { ...bounds.topLeft },
    bottomRight: {
      row: Math.max(bounds.topLeft.row, target.row),
      col: Math.max(bounds.topLeft.col, target.col),
    },
  };
}

export function getTableResizeBoundsForSheetPoint(
  layout: GridLayoutMetrics,
  initialBounds: RectBounds,
  sheetX: number,
  sheetY: number,
): RectBounds {
  const bounds = normalizeBounds(initialBounds);
  const colBoundary = getNearestBoundaryIndex(
    layout.columnBoundaries,
    sheetX,
    bounds.topLeft.col + 1,
  );
  const rowBoundary = getNearestBoundaryIndex(
    layout.rowBoundaries,
    sheetY,
    bounds.topLeft.row + 1,
  );

  return {
    topLeft: { ...bounds.topLeft },
    bottomRight: {
      row: Math.max(bounds.topLeft.row, rowBoundary - 1),
      col: Math.max(bounds.topLeft.col, colBoundary - 1),
    },
  };
}

export function findActiveTable(
  tables: readonly GridReadTable[],
  activeSheetId: string,
  activeCell: CellCoord,
): GridReadTable | null {
  return tables.find((table) => {
    if (table.sheetId !== activeSheetId) return false;
    const visibleBounds = getSpreadsheetTableVisibleBounds(table as SpreadsheetTable);
    return !!visibleBounds && isCoordInBounds(activeCell, visibleBounds);
  }) ?? null;
}

export function getTableResizeLayoutRect(
  layout: GridLayoutMetrics,
  bounds: RectBounds,
): LayoutRect | null {
  return getBoundsLayoutRect(layout, bounds);
}

function isCoordInBounds(coord: CellCoord, bounds: RectBounds): boolean {
  return coord.row >= bounds.topLeft.row
    && coord.row <= bounds.bottomRight.row
    && coord.col >= bounds.topLeft.col
    && coord.col <= bounds.bottomRight.col;
}

function getNearestBoundaryIndex(
  boundaries: readonly number[],
  offset: number,
  minIndex: number,
): number {
  const maxIndex = boundaries.length - 1;
  const lowerBound = Math.max(0, Math.min(minIndex, maxIndex));
  if (maxIndex <= lowerBound) return lowerBound;

  const minOffset = boundaries[lowerBound] ?? 0;
  const maxOffset = boundaries[maxIndex] ?? minOffset;
  if (offset <= minOffset) return lowerBound;
  if (offset >= maxOffset) return maxIndex;

  let low = lowerBound;
  let high = maxIndex;
  while (low < high) {
    const mid = Math.floor((low + high) / 2);
    if ((boundaries[mid] ?? 0) < offset) {
      low = mid + 1;
    } else {
      high = mid;
    }
  }

  const right = low;
  const left = Math.max(lowerBound, right - 1);
  const leftOffset = boundaries[left] ?? minOffset;
  const rightOffset = boundaries[right] ?? maxOffset;
  return offset - leftOffset < rightOffset - offset ? left : right;
}
