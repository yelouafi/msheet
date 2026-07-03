import type {
  SheetObject,
  SheetObjectAnchor,
} from "@msheet/core/types";
import type { ChartRenderReadModel } from "@msheet/charts";
import {
  getCellLayoutRect,
  type GridLayoutMetrics,
  type LayoutRect,
} from "@msheet/grid-layout";
import type { GridOverlayViewModelBase } from "./grid-overlay-view-model";
import { getSheetOverlayHostLocalRect } from "./sheet-overlay-view-model";
import type { GridRenderTransaction } from "./transaction";

export interface GridSheetObjectCommandModel {
  createDeleteCommand: (objectId: string) => unknown;
  createDuplicateCommand: (objectId: string) => unknown;
  createSelectCommand: (objectId: string | null) => unknown;
  createUpdateAnchorCommand: (
    objectId: string,
    anchor: SheetObjectAnchor,
  ) => unknown;
  createUpdateAnchorFromSheetRectCommand: (
    objectId: string,
    sheetRect: LayoutRect,
  ) => unknown;
  dispatchCommand: (command: unknown) => boolean;
}

export type GridSheetObjectCommandSource =
  Omit<GridSheetObjectCommandModel, "createUpdateAnchorFromSheetRectCommand">
  & Partial<Pick<GridSheetObjectCommandModel, "createUpdateAnchorFromSheetRectCommand">>;

export interface GridSheetObjectViewModel extends GridOverlayViewModelBase<"sheet-object"> {
  anchor: SheetObjectAnchor;
  chartRenderModel?: ChartRenderReadModel | null;
  name: string;
  object: SheetObject;
  rect: LayoutRect;
  selected: boolean;
  sheetRect: LayoutRect;
  zIndex: number;
}

export interface GridSheetObjectOverlayViewModel
  extends GridOverlayViewModelBase<"sheet-object-overlay"> {
  commands: GridSheetObjectCommandModel;
  objects: readonly GridSheetObjectViewModel[];
  selectedObjectId: string | null;
}

export interface GridSheetObjectOverlaySource {
  chartRenderReadModelByObjectId?: Record<string, ChartRenderReadModel | null | undefined>;
  commands?: GridSheetObjectCommandSource;
  objects: readonly SheetObject[];
  selectedObjectId: string | null;
}

export interface CreateGridSheetObjectOverlayViewModelInput {
  layout: GridLayoutMetrics;
  renderTransaction: GridRenderTransaction;
  source?: GridSheetObjectOverlaySource;
}

export function createGridSheetObjectOverlayViewModel({
  layout,
  renderTransaction,
  source = {
    objects: [],
    selectedObjectId: null,
  },
}: CreateGridSheetObjectOverlayViewModelInput): GridSheetObjectOverlayViewModel {
  const commands = createGridSheetObjectCommandModel(layout, source.commands);
  return {
    commands,
    id: "sheet-object-overlay",
    kind: "sheet-object-overlay",
    objects: source.objects
      .map((object) => createGridSheetObjectViewModel({
        layout,
        chartRenderModel: source.chartRenderReadModelByObjectId?.[object.id] ?? null,
        object,
        renderTransaction,
        selected: source.selectedObjectId === object.id,
      }))
      .filter((object): object is GridSheetObjectViewModel => object !== null)
      .sort((a, b) => a.zIndex - b.zIndex || a.id.localeCompare(b.id)),
    selectedObjectId: source.selectedObjectId,
  };
}

export function createDefaultGridSheetObjectCommandModel(
  layout?: GridLayoutMetrics,
): GridSheetObjectCommandModel {
  return createGridSheetObjectCommandModel(layout, undefined);
}

function createGridSheetObjectCommandModel(
  layout: GridLayoutMetrics | undefined,
  sourceCommands: GridSheetObjectCommandSource | undefined,
): GridSheetObjectCommandModel {
  const commands = sourceCommands ?? {
    createDeleteCommand: (objectId) => ({ kind: "deleteSheetObject", objectId }),
    createDuplicateCommand: (objectId) => ({ kind: "duplicateSheetObject", objectId }),
    createSelectCommand: (objectId) => ({ kind: "selectSheetObject", objectId }),
    createUpdateAnchorCommand: (objectId, anchor) => ({
      anchor,
      kind: "updateSheetObjectAnchor",
      objectId,
    }),
    dispatchCommand: () => false,
  };

  return {
    ...commands,
    createUpdateAnchorFromSheetRectCommand: commands.createUpdateAnchorFromSheetRectCommand
      ?? ((objectId, sheetRect) => commands.createUpdateAnchorCommand(
        objectId,
        createSheetObjectAnchorFromSheetRect(layout, sheetRect),
      )),
  };
}

function createGridSheetObjectViewModel({
  layout,
  object,
  chartRenderModel,
  renderTransaction,
  selected,
}: {
  chartRenderModel: ChartRenderReadModel | null;
  layout: GridLayoutMetrics;
  object: SheetObject;
  renderTransaction: GridRenderTransaction;
  selected: boolean;
}): GridSheetObjectViewModel | null {
  const cellRect = getCellLayoutRect(layout, object.anchor.cell);
  if (!cellRect) return null;

  const sheetRect = {
    left: cellRect.left + object.anchor.offsetX,
    top: cellRect.top + object.anchor.offsetY,
    width: object.anchor.width,
    height: object.anchor.height,
  };
  const rect = getSheetOverlayHostLocalRect(renderTransaction, {
    rect: sheetRect,
    stickyX: object.anchor.cell.col < renderTransaction.freeze.frozenColumns,
    stickyY: object.anchor.cell.row < renderTransaction.freeze.frozenRows,
  });
  if (!rect) return null;

  return {
    anchor: {
      ...object.anchor,
      cell: { ...object.anchor.cell },
    },
    chartRenderModel,
    id: object.id,
    kind: "sheet-object",
    name: object.name,
    object,
    rect,
    selected,
    sheetRect,
    zIndex: object.zIndex,
  };
}

function createSheetObjectAnchorFromSheetRect(
  layout: GridLayoutMetrics | undefined,
  sheetRect: LayoutRect,
): SheetObjectAnchor {
  const cell = layout
    ? {
        col: findNearestAnchorBoundaryIndex(layout.columnBoundaries, sheetRect.left),
        row: findNearestAnchorBoundaryIndex(layout.rowBoundaries, sheetRect.top),
      }
    : { row: 0, col: 0 };
  const left = layout?.columnBoundaries[cell.col] ?? 0;
  const top = layout?.rowBoundaries[cell.row] ?? 0;

  return {
    cell,
    offsetX: Math.round(sheetRect.left - left),
    offsetY: Math.round(sheetRect.top - top),
    width: Math.max(24, Math.round(sheetRect.width)),
    height: Math.max(24, Math.round(sheetRect.height)),
  };
}

function findNearestAnchorBoundaryIndex(boundaries: readonly number[], offset: number): number {
  const count = boundaries.length - 1;
  if (count <= 0) return 0;
  const lastCellIndex = Math.max(0, count - 1);

  let nearestIndex = 0;
  let nearestDistance = Number.POSITIVE_INFINITY;
  for (let index = 0; index <= lastCellIndex; index += 1) {
    const boundary = boundaries[index] ?? 0;
    const distance = Math.abs(offset - boundary);
    if (distance < nearestDistance) {
      nearestDistance = distance;
      nearestIndex = index;
    }
  }

  return nearestIndex;
}
