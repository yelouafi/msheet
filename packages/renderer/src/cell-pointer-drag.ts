import type { CellCoord } from "@msheet/core/types";
import type {
  GridDragLifecycleController,
} from "./grid-drag-lifecycle";

export interface GridCellPointerDragModel {
  intent: GridCellPointerDragUpdateIntent | null;
  startCell: CellCoord;
  target: CellCoord;
}

export interface GridCellPointerDragControllerInput {
  startCell: CellCoord;
}

export interface GridCellPointerDragUpdateIntent {
  coord: CellCoord;
  kind: "move-cell-pointer-drag";
}

export interface GridCellPointerDragStopIntent {
  finalTarget: CellCoord | null;
  kind: "finish-cell-pointer-drag";
}

export type GridCellPointerDragController = GridDragLifecycleController<
  GridCellPointerDragModel,
  CellCoord,
  null,
  GridCellPointerDragStopIntent
>;

export function createGridCellPointerDragController({
  startCell,
}: GridCellPointerDragControllerInput): GridCellPointerDragController {
  return {
    getPreview: () => null,
    start: () => createGridCellPointerDragModel(startCell),
    stop: ({ target }) => ({
      intent: {
        finalTarget: target ? copyCellCoord(target) : null,
        kind: "finish-cell-pointer-drag",
      },
      model: null,
    }),
    update: ({ model, target }) => updateGridCellPointerDragModel({
      model,
      target,
    }),
  };
}

export function createGridCellPointerDragModel(
  startCell: CellCoord,
): GridCellPointerDragModel {
  return {
    intent: null,
    startCell: copyCellCoord(startCell),
    target: copyCellCoord(startCell),
  };
}

export function updateGridCellPointerDragModel({
  model,
  target,
}: {
  model: GridCellPointerDragModel;
  target: CellCoord | null;
}): GridCellPointerDragModel {
  if (!target) {
    return {
      ...model,
      intent: null,
    };
  }

  const nextTarget = copyCellCoord(target);
  return {
    ...model,
    intent: {
      coord: nextTarget,
      kind: "move-cell-pointer-drag",
    },
    target: nextTarget,
  };
}

function copyCellCoord(coord: CellCoord): CellCoord {
  return {
    col: coord.col,
    row: coord.row,
  };
}
