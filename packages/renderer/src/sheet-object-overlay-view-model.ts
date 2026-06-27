import type {
  SheetObject,
  SheetObjectAnchor,
} from "@msheet/core/types";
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
  dispatchCommand: (command: unknown) => boolean;
}

export interface GridSheetObjectViewModel extends GridOverlayViewModelBase<"sheet-object"> {
  anchor: SheetObjectAnchor;
  name: string;
  object: SheetObject;
  rect: LayoutRect;
  selected: boolean;
  zIndex: number;
}

export interface GridSheetObjectOverlayViewModel
  extends GridOverlayViewModelBase<"sheet-object-overlay"> {
  commands: GridSheetObjectCommandModel;
  objects: readonly GridSheetObjectViewModel[];
  selectedObjectId: string | null;
}

export interface GridSheetObjectOverlaySource {
  commands?: GridSheetObjectCommandModel;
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
  return {
    commands: source.commands ?? createDefaultGridSheetObjectCommandModel(),
    id: "sheet-object-overlay",
    kind: "sheet-object-overlay",
    objects: source.objects
      .map((object) => createGridSheetObjectViewModel({
        layout,
        object,
        renderTransaction,
        selected: source.selectedObjectId === object.id,
      }))
      .filter((object): object is GridSheetObjectViewModel => object !== null)
      .sort((a, b) => a.zIndex - b.zIndex || a.id.localeCompare(b.id)),
    selectedObjectId: source.selectedObjectId,
  };
}

export function createDefaultGridSheetObjectCommandModel(): GridSheetObjectCommandModel {
  return {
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
}

function createGridSheetObjectViewModel({
  layout,
  object,
  renderTransaction,
  selected,
}: {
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
    id: object.id,
    kind: "sheet-object",
    name: object.name,
    object,
    rect,
    selected,
    zIndex: object.zIndex,
  };
}
