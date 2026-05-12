import type { GridLayoutMetrics } from "@msheet/grid-layout";
import type { GridRenderTransaction } from "./transaction";

export interface GridRootElementHostModel {
  className: string;
  tabIndex: number;
  testId: string;
}

export interface GridRootHostModel {
  root: GridRootElementHostModel;
  scrollSizer: GridScrollSizerElementHostModel;
  surface: GridSurfaceElementHostModel;
}

export interface GridRootHostModelInput {
  layout: Pick<GridLayoutMetrics, "height" | "width">;
  renderTransaction: Pick<GridRenderTransaction, "freeze" | "sheetSurfaceRect">;
  surfaceCursor?: string | null;
}

export interface GridScrollSizerElementHostModel {
  ariaHidden: boolean;
  className: string;
  style: GridScrollSizerElementHostStyle;
  testId: string;
}

export interface GridScrollSizerElementHostModelInput {
  layout: Pick<GridLayoutMetrics, "height" | "width">;
  renderTransaction: Pick<GridRenderTransaction, "freeze" | "sheetSurfaceRect">;
}

export interface GridScrollSizerElementHostStyle {
  height: string;
  width: string;
}

export interface GridSurfaceElementHostModel {
  className: string;
  style: GridSurfaceElementHostStyle;
  testId: string;
}

export interface GridSurfaceElementHostModelInput {
  layout: Pick<GridLayoutMetrics, "height" | "width">;
  renderTransaction: Pick<GridRenderTransaction, "freeze" | "sheetSurfaceRect">;
  surfaceCursor?: string | null;
}

export interface GridSurfaceElementHostStyle {
  cursor?: string;
  height: string;
  left: string;
  top: string;
  touchAction: "none";
  width: string;
}

const GRID_ROOT_CLASS_NAME =
  "min-w-0 flex-1 overflow-auto outline-none relative select-none";
const GRID_ROOT_TEST_ID = "grid-root";
const GRID_SCROLL_SIZER_CLASS_NAME = "pointer-events-none";
const GRID_SCROLL_SIZER_TEST_ID = "grid-scroll-sizer";
const GRID_SURFACE_CLASS_NAME = "absolute z-[2] select-none";
const GRID_SURFACE_TEST_ID = "grid-surface";

export function createGridRootElementHostModel(): GridRootElementHostModel {
  return {
    className: GRID_ROOT_CLASS_NAME,
    tabIndex: 0,
    testId: GRID_ROOT_TEST_ID,
  };
}

export function createGridRootHostModel(
  input: GridRootHostModelInput,
): GridRootHostModel {
  return {
    root: createGridRootElementHostModel(),
    scrollSizer: createGridScrollSizerElementHostModel(input),
    surface: createGridSurfaceElementHostModel(input),
  };
}

export function createGridScrollSizerElementHostModel({
  layout,
  renderTransaction,
}: GridScrollSizerElementHostModelInput): GridScrollSizerElementHostModel {
  const height = renderTransaction.sheetSurfaceRect.top
    + layout.height
    + renderTransaction.freeze.height;
  const width = renderTransaction.sheetSurfaceRect.left
    + layout.width
    + renderTransaction.freeze.width;

  return {
    ariaHidden: true,
    className: GRID_SCROLL_SIZER_CLASS_NAME,
    style: {
      height: `${height}px`,
      width: `${width}px`,
    },
    testId: GRID_SCROLL_SIZER_TEST_ID,
  };
}

export function createGridSurfaceElementHostModel({
  layout,
  renderTransaction,
  surfaceCursor = null,
}: GridSurfaceElementHostModelInput): GridSurfaceElementHostModel {
  return {
    className: GRID_SURFACE_CLASS_NAME,
    style: {
      height: `${layout.height + renderTransaction.freeze.height}px`,
      left: `${renderTransaction.sheetSurfaceRect.left}px`,
      top: `${renderTransaction.sheetSurfaceRect.top}px`,
      touchAction: "none",
      width: `${layout.width + renderTransaction.freeze.width}px`,
      ...(surfaceCursor ? { cursor: surfaceCursor } : {}),
    },
    testId: GRID_SURFACE_TEST_ID,
  };
}
