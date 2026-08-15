import type { GridViewportScrollSnapshot } from "./grid-client-point";
import {
  resolveGridRootScrollBy,
  resolveGridRootScrollTo,
  type GridRootScrollDelta,
  type GridRootScrollModel,
} from "./grid-root-scroll-model";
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
  scrollBy: (delta: GridRootScrollDelta) => void;
  scrollTo: (scroll: GridViewportScrollSnapshot) => void;
}

export interface GridRootViewportControllerInput {
  getScrollModel?: (viewport: GridViewportState) => GridRootScrollModel;
  updateViewportState: GridRootViewportStateUpdater;
}

export function createGridRootViewportController({
  getScrollModel,
  updateViewportState,
}: GridRootViewportControllerInput): GridRootViewportController {
  const scrollTo = (scroll: GridViewportScrollSnapshot) => {
    updateViewportState((current) =>
      updateGridViewportScroll(
        current,
        resolveScrollTo(current, scroll, getScrollModel),
      ),
    );
  };

  return {
    applyScroll: scrollTo,
    applySize: (size) => {
      updateViewportState((current) => {
        const sized = updateGridViewportSize(current, size);
        return updateGridViewportScroll(
          sized,
          resolveScrollTo(sized, getCurrentScroll(sized), getScrollModel),
        );
      });
    },
    scrollBy: (delta) => {
      updateViewportState((current) =>
        updateGridViewportScroll(
          current,
          resolveScrollBy(current, delta, getScrollModel),
        ),
      );
    },
    scrollTo,
  };
}

function resolveScrollBy(
  current: GridViewportState,
  delta: GridRootScrollDelta,
  getScrollModel: GridRootViewportControllerInput["getScrollModel"],
): GridViewportScrollSnapshot {
  const currentScroll = getCurrentScroll(current);
  const model = getScrollModel?.(current);
  if (!model) {
    return {
      scrollLeft: currentScroll.scrollLeft + delta.deltaLeft,
      scrollTop: currentScroll.scrollTop + delta.deltaTop,
    };
  }
  return resolveGridRootScrollBy(model, currentScroll, delta);
}

function resolveScrollTo(
  current: GridViewportState,
  scroll: GridViewportScrollSnapshot,
  getScrollModel: GridRootViewportControllerInput["getScrollModel"],
): GridViewportScrollSnapshot {
  const model = getScrollModel?.(current);
  return model ? resolveGridRootScrollTo(model, scroll) : scroll;
}

function getCurrentScroll(
  viewport: GridViewportState,
): GridViewportScrollSnapshot {
  return {
    scrollLeft: viewport.scrollLeft,
    scrollTop: viewport.scrollTop,
  };
}
