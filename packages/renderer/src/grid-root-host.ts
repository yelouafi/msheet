import type { GridLayoutMetrics } from "@msheet/grid-layout";
import type { GridRenderTransaction } from "./transaction";

export interface GridRootElementHostModel {
  className: string;
  style: GridRootElementHostStyle;
  tabIndex: number;
  testId: string;
}

export interface GridRootHostModel {
  root: GridRootElementHostModel;
  interactionLayer: GridInteractionLayerHostModel;
}

export interface GridRootHostModelInput {
  layout: Pick<GridLayoutMetrics, "height" | "width">;
  renderTransaction: Pick<GridRenderTransaction, "freeze" | "sheetSurfaceRect">;
}

export interface GridInteractionLayerHostModel {
  className: string;
  style: GridInteractionLayerHostStyle;
  testId: string;
}

export interface GridInteractionLayerHostModelInput {
  layout: Pick<GridLayoutMetrics, "height" | "width">;
  renderTransaction: Pick<GridRenderTransaction, "freeze" | "sheetSurfaceRect">;
}

export interface GridInteractionLayerHostStyle {
  height: string;
  left: string;
  pointerEvents: "none";
  position: "absolute";
  top: string;
  touchAction: "none";
  userSelect: "none";
  width: string;
  zIndex: number;
}

export interface GridRootElementHostStyle {
  flex: string;
  minWidth: string;
  outline: string;
  overflow: "hidden";
  position: "relative";
  userSelect: "none";
}

const GRID_ROOT_CLASS_NAME =
  "min-w-0 flex-1 overflow-hidden outline-none relative select-none";
const GRID_ROOT_TEST_ID = "grid-root";
const GRID_INTERACTION_LAYER_CLASS_NAME = "pointer-events-none absolute z-[2] select-none";
const GRID_INTERACTION_LAYER_TEST_ID = "grid-interaction-layer";

export function createGridRootElementHostModel(): GridRootElementHostModel {
  return {
    className: GRID_ROOT_CLASS_NAME,
    style: {
      flex: "1 1 0%",
      minWidth: "0",
      outline: "none",
      overflow: "hidden",
      position: "relative",
      userSelect: "none",
    },
    tabIndex: 0,
    testId: GRID_ROOT_TEST_ID,
  };
}

export function createGridRootHostModel(
  input: GridRootHostModelInput,
): GridRootHostModel {
  return {
    root: createGridRootElementHostModel(),
    interactionLayer: createGridInteractionLayerHostModel(input),
  };
}

export function createGridInteractionLayerHostModel({
  layout,
  renderTransaction,
}: GridInteractionLayerHostModelInput): GridInteractionLayerHostModel {
  return {
    className: GRID_INTERACTION_LAYER_CLASS_NAME,
    style: {
      height: `${layout.height + renderTransaction.freeze.height}px`,
      left: `${renderTransaction.sheetSurfaceRect.left}px`,
      pointerEvents: "none",
      position: "absolute",
      top: `${renderTransaction.sheetSurfaceRect.top}px`,
      touchAction: "none",
      userSelect: "none",
      width: `${layout.width + renderTransaction.freeze.width}px`,
      zIndex: 2,
    },
    testId: GRID_INTERACTION_LAYER_TEST_ID,
  };
}
