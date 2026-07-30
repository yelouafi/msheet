import type { RectBounds } from "@msheet/core/bounds";
import type { CellCoord } from "@msheet/core/types";
import {
  getBoundsLayoutRect,
  getCellLayoutRect,
  type GridLayoutMetrics,
  type LayoutRect,
} from "@msheet/grid-layout";
import type {
  SpreadsheetPivotTableAxisFieldReadModel,
  SpreadsheetPivotTableGridCellReadModel,
  SpreadsheetPivotTableGridHeaderRole,
  SpreadsheetPivotTableGridMemberExpansionReadModel,
  SpreadsheetPivotTableGridOverlayReadModel,
} from "@msheet/session";
import {
  createSheetOverlayButtonModel,
  type OverlayPanePlacement,
} from "./overlay-commands";
import { getSheetOverlayHostLocalRect } from "./sheet-overlay-view-model";
import type { GridOverlayViewModelBase } from "./grid-overlay-view-model";
import {
  getSheetOverlayRenderGeometry,
  type GridRenderTransaction,
  type SheetOverlayRenderGeometry,
} from "./transaction";

const PIVOT_AFFORDANCE_SIZE = 18;
const PIVOT_AFFORDANCE_GAP = 2;
const PIVOT_MEMBER_EXPANSION_SIZE = 16;
const PIVOT_MEMBER_EXPANSION_START_INSET = 8;

export type GridPivotTableOutlineSide = "top" | "right" | "bottom" | "left";

export interface GridPivotTableOutlineFrameViewModel
  extends GridOverlayViewModelBase<"pivot-table-outline-frame"> {
  rect: LayoutRect;
  sides: Readonly<Record<GridPivotTableOutlineSide, boolean>>;
}

export interface GridPivotTableCellViewModel
  extends GridOverlayViewModelBase<"pivot-table-cell"> {
  coord: CellCoord;
  fieldId?: string;
  measureId?: string;
  memberId?: string;
  rect: LayoutRect;
  role: SpreadsheetPivotTableGridCellReadModel["role"];
}

export interface GridPivotTableFieldHeaderAnchorViewModel
  extends GridOverlayViewModelBase<"pivot-table-field-header-anchor"> {
  axisField?: SpreadsheetPivotTableAxisFieldReadModel;
  buttonRect: LayoutRect;
  coord: CellCoord;
  fieldId?: string;
  isFiltered: boolean;
  label: string;
  measureId?: string;
  role: SpreadsheetPivotTableGridHeaderRole;
  sortDirection?: "ascending" | "descending";
}

export interface GridPivotTableFilterAnchorViewModel
  extends GridOverlayViewModelBase<"pivot-table-filter-anchor"> {
  buttonRect: LayoutRect;
  fieldId: string;
  filterId: string;
  isActive: boolean;
  label: string;
}

export interface GridPivotTableMemberExpansionAnchorViewModel
  extends GridOverlayViewModelBase<"pivot-table-member-expansion-anchor"> {
  axis: SpreadsheetPivotTableGridMemberExpansionReadModel["axis"];
  buttonRect: LayoutRect;
  command: SpreadsheetPivotTableGridMemberExpansionReadModel["command"];
  coord: CellCoord;
  fieldId?: string;
  isExpanded: boolean;
  label: string;
  memberId: string;
}

export interface GridPivotTableOverlayViewModel
  extends GridOverlayViewModelBase<"pivot-table-overlay"> {
  bounds: RectBounds | null;
  cells: GridPivotTableCellViewModel[];
  fieldHeaderAnchors: GridPivotTableFieldHeaderAnchorViewModel[];
  filterAnchors: GridPivotTableFilterAnchorViewModel[];
  memberExpansionAnchors: GridPivotTableMemberExpansionAnchorViewModel[];
  name: string | null;
  outlineFrames: GridPivotTableOutlineFrameViewModel[];
  pivotTableId: string | null;
}

export interface CreateGridPivotTableOverlayViewModelInput {
  layout: GridLayoutMetrics;
  renderTransaction: GridRenderTransaction;
  source?: SpreadsheetPivotTableGridOverlayReadModel | null;
}

export function createGridPivotTableOverlayViewModel({
  layout,
  renderTransaction,
  source = null,
}: CreateGridPivotTableOverlayViewModelInput): GridPivotTableOverlayViewModel {
  if (!source) return createEmptyGridPivotTableOverlayViewModel();

  return {
    bounds: source.bounds,
    cells: createGridPivotTableCellViewModels({
      layout,
      renderTransaction,
      source,
    }),
    fieldHeaderAnchors: source.headers.flatMap((header) => {
      const anchorRect = getCellLayoutRect(layout, header.coord);
      const button = createSheetOverlayButtonModel({
        anchorRect,
        buttonHeight: PIVOT_AFFORDANCE_SIZE,
        buttonRightInset: 2,
        buttonWidth: PIVOT_AFFORDANCE_SIZE,
        renderTransaction,
      });
      const buttonRect = button
        ? getSheetOverlayHostLocalRect(renderTransaction, {
            ...button,
            rect: button.buttonRect,
          })
        : null;
      if (!buttonRect) return [];

      const selectedSortOption = header.axisField?.sortOptions.find(
        (option) => option.id === header.axisField?.sortOptionId,
      );

      return [{
        ...(header.axisField ? { axisField: header.axisField } : {}),
        buttonRect,
        coord: header.coord,
        id: `pivot-table-field-header-anchor:${header.id}`,
        isFiltered: header.axisField?.isFiltered ?? false,
        kind: "pivot-table-field-header-anchor" as const,
        label: header.label,
        role: header.role,
        ...(selectedSortOption?.direction
          ? { sortDirection: selectedSortOption.direction }
          : {}),
        ...(header.fieldId ? { fieldId: header.fieldId } : {}),
        ...(header.measureId ? { measureId: header.measureId } : {}),
      }];
    }),
    filterAnchors: createGridPivotTableFilterAnchors({
      layout,
      renderTransaction,
      source,
    }),
    id: `pivot-table-overlay:${source.pivotTableId}`,
    kind: "pivot-table-overlay",
    memberExpansionAnchors: createGridPivotTableMemberExpansionAnchors({
      layout,
      renderTransaction,
      source,
    }),
    name: source.name,
    outlineFrames: createGridPivotTableOutlineFrames({
      bounds: source.bounds,
      layout,
      pivotTableId: source.pivotTableId,
      renderTransaction,
    }),
    pivotTableId: source.pivotTableId,
  };
}

function createEmptyGridPivotTableOverlayViewModel(): GridPivotTableOverlayViewModel {
  return {
    bounds: null,
    cells: [],
    fieldHeaderAnchors: [],
    filterAnchors: [],
    id: "pivot-table-overlay",
    kind: "pivot-table-overlay",
    memberExpansionAnchors: [],
    name: null,
    outlineFrames: [],
    pivotTableId: null,
  };
}

function createGridPivotTableMemberExpansionAnchors({
  layout,
  renderTransaction,
  source,
}: {
  layout: GridLayoutMetrics;
  renderTransaction: GridRenderTransaction;
  source: SpreadsheetPivotTableGridOverlayReadModel;
}): GridPivotTableMemberExpansionAnchorViewModel[] {
  return source.cells.flatMap((cell) => {
    if (!cell.memberExpansion || !cell.memberId) return [];
    const anchorRect = getCellLayoutRect(layout, cell.coord);
    const button = createSheetOverlayButtonModel({
      anchorRect,
      buttonAlignment: "start",
      buttonHeight: PIVOT_MEMBER_EXPANSION_SIZE,
      buttonStartInset: PIVOT_MEMBER_EXPANSION_START_INSET,
      buttonWidth: PIVOT_MEMBER_EXPANSION_SIZE,
      renderTransaction,
    });
    const buttonRect = button
      ? getSheetOverlayHostLocalRect(renderTransaction, {
          ...button,
          rect: button.buttonRect,
        })
      : null;
    if (!buttonRect) return [];

    return [{
      axis: cell.memberExpansion.axis,
      buttonRect,
      command: { ...cell.memberExpansion.command },
      coord: cell.coord,
      id: `pivot-table-member-expansion-anchor:${cell.id}`,
      isExpanded: cell.memberExpansion.isExpanded,
      kind: "pivot-table-member-expansion-anchor" as const,
      label: cell.memberExpansion.label,
      memberId: cell.memberId,
      ...(cell.fieldId ? { fieldId: cell.fieldId } : {}),
    }];
  });
}

function createGridPivotTableCellViewModels({
  layout,
  renderTransaction,
  source,
}: {
  layout: GridLayoutMetrics;
  renderTransaction: GridRenderTransaction;
  source: SpreadsheetPivotTableGridOverlayReadModel;
}): GridPivotTableCellViewModel[] {
  return source.cells.flatMap((cell) => {
    const sheetRect = getCellLayoutRect(layout, cell.coord);
    if (!sheetRect) return [];
    const geometry = getSheetOverlayRenderGeometry(
      renderTransaction,
      sheetRect,
    );
    if (!geometry?.visibleRect) return [];
    const rect = getHostLocalVisibleRect(renderTransaction, geometry);
    if (!rect) return [];

    return [{
      coord: cell.coord,
      id: `pivot-table-cell:${cell.id}`,
      kind: "pivot-table-cell" as const,
      rect,
      role: cell.role,
      ...(cell.fieldId ? { fieldId: cell.fieldId } : {}),
      ...(cell.measureId ? { measureId: cell.measureId } : {}),
      ...(cell.memberId ? { memberId: cell.memberId } : {}),
    }];
  });
}

function createGridPivotTableFilterAnchors({
  layout,
  renderTransaction,
  source,
}: {
  layout: GridLayoutMetrics;
  renderTransaction: GridRenderTransaction;
  source: SpreadsheetPivotTableGridOverlayReadModel;
}): GridPivotTableFilterAnchorViewModel[] {
  const anchorRect = getCellLayoutRect(layout, {
    row: source.bounds.topLeft.row,
    col: source.bounds.bottomRight.col,
  });
  if (!anchorRect) return [];

  return source.filters.flatMap((filter, index) => {
    const button = createSheetOverlayButtonModel({
      anchorRect,
      buttonHeight: PIVOT_AFFORDANCE_SIZE,
      buttonRightInset: 2 + index * (
        PIVOT_AFFORDANCE_SIZE + PIVOT_AFFORDANCE_GAP
      ),
      buttonWidth: PIVOT_AFFORDANCE_SIZE,
      renderTransaction,
    });
    const buttonRect = button
      ? getSheetOverlayHostLocalRect(renderTransaction, {
          ...button,
          rect: button.buttonRect,
        })
      : null;
    if (!buttonRect) return [];

    return [{
      buttonRect,
      fieldId: filter.fieldId,
      filterId: filter.filterId,
      id: `pivot-table-filter-anchor:${source.pivotTableId}:${filter.filterId}`,
      isActive: filter.isActive,
      kind: "pivot-table-filter-anchor" as const,
      label: filter.label,
    }];
  });
}

function createGridPivotTableOutlineFrames({
  bounds,
  layout,
  pivotTableId,
  renderTransaction,
}: {
  bounds: RectBounds;
  layout: GridLayoutMetrics;
  pivotTableId: string;
  renderTransaction: GridRenderTransaction;
}): GridPivotTableOutlineFrameViewModel[] {
  const rowSegments = splitAxisRange(
    bounds.topLeft.row,
    bounds.bottomRight.row,
    renderTransaction.freeze.frozenRows,
  );
  const colSegments = splitAxisRange(
    bounds.topLeft.col,
    bounds.bottomRight.col,
    renderTransaction.freeze.frozenColumns,
  );
  const frames: GridPivotTableOutlineFrameViewModel[] = [];

  for (const rowSegment of rowSegments) {
    for (const colSegment of colSegments) {
      const frameBounds: RectBounds = {
        topLeft: {
          row: rowSegment.start,
          col: colSegment.start,
        },
        bottomRight: {
          row: rowSegment.end,
          col: colSegment.end,
        },
      };
      const sheetRect = getBoundsLayoutRect(layout, frameBounds);
      if (!sheetRect) continue;
      const geometry = getSheetOverlayRenderGeometry(
        renderTransaction,
        sheetRect,
      );
      if (!geometry?.visibleRect) continue;
      const rect = getHostLocalVisibleRect(renderTransaction, geometry);
      if (!rect) continue;

      frames.push({
        id: [
          "pivot-table-outline-frame",
          pivotTableId,
          rowSegment.start,
          colSegment.start,
        ].join(":"),
        kind: "pivot-table-outline-frame",
        rect,
        sides: {
          top: rowSegment.start === bounds.topLeft.row
            && isGeometryEdgeVisible(geometry, "top"),
          right: colSegment.end === bounds.bottomRight.col
            && isGeometryEdgeVisible(geometry, "right"),
          bottom: rowSegment.end === bounds.bottomRight.row
            && isGeometryEdgeVisible(geometry, "bottom"),
          left: colSegment.start === bounds.topLeft.col
            && isGeometryEdgeVisible(geometry, "left"),
        },
      });
    }
  }

  return frames;
}

function getHostLocalVisibleRect(
  renderTransaction: GridRenderTransaction,
  geometry: SheetOverlayRenderGeometry,
): LayoutRect | null {
  if (!geometry.visibleRect) return null;

  return getSheetOverlayHostLocalRect(renderTransaction, {
    ...getGeometryPlacement(geometry),
    rect: geometry.visibleRect,
  });
}

function getGeometryPlacement(
  geometry: SheetOverlayRenderGeometry,
): OverlayPanePlacement {
  return {
    stickyLeftOffset: geometry.stickyLeftOffset,
    stickyTopOffset: geometry.stickyTopOffset,
    stickyX: geometry.stickyX,
    stickyY: geometry.stickyY,
  };
}

function isGeometryEdgeVisible(
  geometry: SheetOverlayRenderGeometry,
  side: GridPivotTableOutlineSide,
): boolean {
  const visible = geometry.visibleRect;
  if (!visible) return false;
  const epsilon = 0.01;

  switch (side) {
    case "top":
      return Math.abs(visible.top - geometry.rect.top) <= epsilon;
    case "right":
      return Math.abs(
        visible.left + visible.width - geometry.rect.left - geometry.rect.width,
      ) <= epsilon;
    case "bottom":
      return Math.abs(
        visible.top + visible.height - geometry.rect.top - geometry.rect.height,
      ) <= epsilon;
    case "left":
      return Math.abs(visible.left - geometry.rect.left) <= epsilon;
  }
}

function splitAxisRange(
  start: number,
  end: number,
  frozenCount: number,
): { start: number; end: number }[] {
  if (frozenCount <= 0 || end < frozenCount || start >= frozenCount) {
    return [{ start, end }];
  }

  return [
    { start, end: frozenCount - 1 },
    { start: frozenCount, end },
  ];
}
