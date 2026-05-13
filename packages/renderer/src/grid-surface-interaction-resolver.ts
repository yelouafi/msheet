import type { CellCoord } from "@msheet/core/types";
import type { GridLayoutMetrics } from "@msheet/grid-layout";
import {
  getGridClientPoint,
  getGridClientX,
  getGridClientY,
  getGridViewportScrollSnapshot,
  type GridClientPointHost,
} from "./grid-client-point";
import { createGridInteractionController } from "./grid-interaction-controller";
import type {
  GridInteractionBodyOverlayHit,
  GridInteractionFrameModel,
} from "./grid-interaction-hit-testing";
import { createGridRenderController } from "./grid-render-controller";
import type { GridHeaderHit } from "./header-hit-testing";
import type { TableSelectionHit } from "./table-selection-hit-testing";
import type {
  GridRenderTransaction,
  SheetPoint,
} from "./transaction";

const gridInteractionController = createGridInteractionController();
const gridRenderController = createGridRenderController();

export type GridCellPointResolver = (
  clientX: number,
  clientY: number,
  clampToGrid?: boolean,
) => CellCoord | null;

export type GridSheetPointResolver = (
  clientX: number,
  clientY: number,
) => SheetPoint | null;

export interface GridSurfaceInteractionResolver {
  getBodyOverlayHit: (clientX: number, clientY: number) => GridInteractionBodyOverlayHit | null;
  getCellFromPoint: GridCellPointResolver;
  getColumnHeaderFromPoint: (clientX: number, clampToGrid?: boolean) => number | null;
  getHeaderHit: (clientX: number, clientY: number) => GridHeaderHit | null;
  getRowHeaderFromPoint: (clientY: number, clampToGrid?: boolean) => number | null;
  getTableSelectionHit: (
    clientX: number,
    clientY: number,
    clickCount: number,
  ) => TableSelectionHit | null;
  getSheetPointFromPoint: GridSheetPointResolver;
}

export interface GridSurfacePointResolverModel {
  getCellFromPoint: GridCellPointResolver;
  getSheetPointFromPoint: GridSheetPointResolver;
}

export interface GridSurfaceResolverModel extends GridSurfacePointResolverModel {
  interactionResolver: GridSurfaceInteractionResolver;
}

interface GridSurfaceResolverInput {
  getGrid: () => GridClientPointHost | null;
}

interface GridSurfaceCellPointResolverInput extends GridSurfaceResolverInput {
  layout: GridLayoutMetrics;
  renderTransaction: GridRenderTransaction;
}

interface GridSurfaceSheetPointResolverInput extends GridSurfaceResolverInput {
  renderTransaction: GridRenderTransaction;
}

interface GridSurfaceInteractionResolverInput extends GridSurfaceResolverInput {
  getSheetPointFromPoint: GridSheetPointResolver;
  interactionFrameModel: GridInteractionFrameModel;
}

export interface GridSurfacePointResolverModelInput extends GridSurfaceResolverInput {
  layout: GridLayoutMetrics;
  renderTransaction: GridRenderTransaction;
}

export interface GridSurfaceResolverModelInput extends GridSurfaceResolverInput {
  interactionFrameModel: GridInteractionFrameModel;
}

export function createGridSurfacePointResolverModel({
  getGrid,
  layout,
  renderTransaction,
}: GridSurfacePointResolverModelInput): GridSurfacePointResolverModel {
  return {
    getCellFromPoint: createGridSurfaceCellPointResolver({
      getGrid,
      layout,
      renderTransaction,
    }),
    getSheetPointFromPoint: createGridSurfaceSheetPointResolver({
      getGrid,
      renderTransaction,
    }),
  };
}

export function createGridSurfaceResolverModel({
  getGrid,
  interactionFrameModel,
}: GridSurfaceResolverModelInput): GridSurfaceResolverModel {
  const pointModel = createGridSurfacePointResolverModel({
    getGrid,
    layout: interactionFrameModel.layout,
    renderTransaction: interactionFrameModel.renderTransaction,
  });

  return {
    ...pointModel,
    interactionResolver: createGridSurfaceInteractionResolver({
      getGrid,
      getSheetPointFromPoint: pointModel.getSheetPointFromPoint,
      interactionFrameModel,
    }),
  };
}

export function createGridSurfaceCellPointResolver({
  getGrid,
  layout,
  renderTransaction,
}: GridSurfaceCellPointResolverInput): GridCellPointResolver {
  return (clientX, clientY, clampToGrid = false) => {
    const grid = getGrid();
    if (!grid) return null;

    return gridInteractionController.resolveCellHit({
      clampToGrid,
      layout,
      point: getGridClientPoint(grid, clientX, clientY),
      renderTransaction,
      viewport: getGridViewportScrollSnapshot(grid),
    });
  };
}

export function createGridSurfaceSheetPointResolver({
  getGrid,
  renderTransaction,
}: GridSurfaceSheetPointResolverInput): GridSheetPointResolver {
  return (clientX, clientY) => {
    const grid = getGrid();
    if (!grid) return null;

    return gridRenderController.getSheetPointFromGridPoint({
      point: getGridClientPoint(grid, clientX, clientY),
      renderTransaction,
      viewport: getGridViewportScrollSnapshot(grid),
    });
  };
}

export function createGridSurfaceInteractionResolver({
  getGrid,
  getSheetPointFromPoint,
  interactionFrameModel,
}: GridSurfaceInteractionResolverInput): GridSurfaceInteractionResolver {
  return {
    getBodyOverlayHit: (clientX, clientY) => {
      const grid = getGrid();
      if (!grid) return null;

      return gridInteractionController.resolveFrameBodyOverlayHit({
        frameModel: interactionFrameModel,
        point: getGridClientPoint(grid, clientX, clientY),
      });
    },
    getCellFromPoint: (clientX, clientY, clampToGrid = false) => {
      const grid = getGrid();
      if (!grid) return null;

      return gridInteractionController.resolveFrameCellHit({
        clampToGrid,
        frameModel: interactionFrameModel,
        point: getGridClientPoint(grid, clientX, clientY),
        viewport: getGridViewportScrollSnapshot(grid),
      });
    },
    getColumnHeaderFromPoint: (clientX, clampToGrid = false) => {
      const grid = getGrid();
      if (!grid) return null;

      return gridInteractionController.resolveFrameColumnHeaderAtPoint({
        clampToGrid,
        frameModel: interactionFrameModel,
        point: { x: getGridClientX(grid, clientX), y: 0 },
        viewport: getGridViewportScrollSnapshot(grid),
      });
    },
    getHeaderHit: (clientX, clientY) => {
      const grid = getGrid();
      if (!grid) return null;

      return gridInteractionController.resolveFrameHeaderHit({
        frameModel: interactionFrameModel,
        point: getGridClientPoint(grid, clientX, clientY),
        viewport: getGridViewportScrollSnapshot(grid),
      });
    },
    getRowHeaderFromPoint: (clientY, clampToGrid = false) => {
      const grid = getGrid();
      if (!grid) return null;

      return gridInteractionController.resolveFrameRowHeaderAtPoint({
        clampToGrid,
        frameModel: interactionFrameModel,
        point: { x: 0, y: getGridClientY(grid, clientY) },
        viewport: getGridViewportScrollSnapshot(grid),
      });
    },
    getSheetPointFromPoint,
    getTableSelectionHit: (clientX, clientY, clickCount) => {
      const grid = getGrid();
      if (!grid) return null;

      return gridInteractionController.resolveFrameTableSelectionHit({
        clickCount,
        frameModel: interactionFrameModel,
        point: getGridClientPoint(grid, clientX, clientY),
        viewport: getGridViewportScrollSnapshot(grid),
      });
    },
  };
}
