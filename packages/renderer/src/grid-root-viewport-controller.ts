import type { GridViewportScrollSnapshot } from "./grid-client-point";
import {
  updateGridViewportScroll,
  updateGridViewportSize,
  type GridViewportSizeSnapshot,
  type GridViewportState,
} from "./grid-viewport-state";

export type GridRootViewportStateUpdate = (
  current: GridViewportState,
) => GridViewportState;

export type GridRootViewportStateUpdater = (
  update: GridRootViewportStateUpdate,
) => void;

export interface GridRootViewportController {
  applyScroll: (scroll: GridViewportScrollSnapshot) => void;
  applySize: (size: GridViewportSizeSnapshot) => void;
}

export interface GridRootViewportControllerInput {
  updateViewportState: GridRootViewportStateUpdater;
}

export function createGridRootViewportController({
  updateViewportState,
}: GridRootViewportControllerInput): GridRootViewportController {
  return {
    applyScroll: (scroll) => {
      updateViewportState((current) =>
        updateGridViewportScroll(current, scroll),
      );
    },
    applySize: (size) => {
      updateViewportState((current) =>
        updateGridViewportSize(current, size),
      );
    },
  };
}
