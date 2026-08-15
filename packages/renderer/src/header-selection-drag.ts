import type {
  GridDragLifecycleController,
} from "./grid-drag-lifecycle";

export type GridHeaderSelectionDragAxis = "column" | "row";

export type GridHeaderSelectionDragTarget =
  | { axis: "column"; col: number }
  | { axis: "row"; row: number };

export type GridHeaderSelectionDragIntent =
  | { col: number; kind: "extend-column-header-selection" }
  | { kind: "extend-row-header-selection"; row: number };

export interface GridHeaderSelectionDragModel {
  axis: GridHeaderSelectionDragAxis;
  intent: GridHeaderSelectionDragIntent | null;
}

export interface GridHeaderSelectionDragControllerInput {
  axis: GridHeaderSelectionDragAxis;
}

export type GridHeaderSelectionDragController = GridDragLifecycleController<
  GridHeaderSelectionDragModel,
  GridHeaderSelectionDragTarget,
  null,
  null
>;

export function createGridHeaderSelectionDragController({
  axis,
}: GridHeaderSelectionDragControllerInput): GridHeaderSelectionDragController {
  return {
    getPreview: () => null,
    start: () => createGridHeaderSelectionDragModel(axis),
    stop: () => ({
      intent: null,
      model: null,
    }),
    update: ({ model, target }) => updateGridHeaderSelectionDragModel({
      model,
      target,
    }),
  };
}

export function createGridHeaderSelectionDragModel(
  axis: GridHeaderSelectionDragAxis,
): GridHeaderSelectionDragModel {
  return {
    axis,
    intent: null,
  };
}

export function updateGridHeaderSelectionDragModel({
  model,
  target,
}: {
  model: GridHeaderSelectionDragModel;
  target: GridHeaderSelectionDragTarget | null;
}): GridHeaderSelectionDragModel {
  if (!target || target.axis !== model.axis) {
    return {
      ...model,
      intent: null,
    };
  }

  return {
    ...model,
    intent: target.axis === "column"
      ? {
          col: target.col,
          kind: "extend-column-header-selection",
        }
      : {
          kind: "extend-row-header-selection",
          row: target.row,
        },
  };
}
