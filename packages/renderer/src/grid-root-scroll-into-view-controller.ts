import type { LayoutRect } from "@msheet/grid-layout";
import type { GridViewportScrollSnapshot } from "./grid-client-point";
import {
  createGridRootScrollCommand,
  type GridRootScrollCommand,
} from "./grid-root-scroll-command";
import {
  resolveGridRootScrollTo,
  type GridRootScrollModel,
} from "./grid-root-scroll-model";
import type { GridViewportSizeSnapshot } from "./grid-viewport-state";
import type {
  FreezePaneMetrics,
  RenderSurfaceChrome,
} from "./transaction";

export interface GridRootScrollIntoViewController {
  resolveScrollIntoViewCommand: (
    input: GridRootScrollIntoViewControllerResolveInput,
  ) => GridRootScrollCommand;
}

export interface GridRootScrollIntoViewControllerInput {
  chrome: RenderSurfaceChrome;
  freeze: Pick<FreezePaneMetrics, "height" | "width">;
  getScrollModel: (
    viewportSize?: GridViewportSizeSnapshot,
  ) => GridRootScrollModel;
}

export interface GridRootScrollIntoViewControllerResolveInput {
  currentScroll: GridViewportScrollSnapshot;
  targetRect: Pick<LayoutRect, "height" | "left" | "top" | "width">;
  viewportSize?: GridViewportSizeSnapshot;
}

export function createGridRootScrollIntoViewController({
  chrome,
  freeze,
  getScrollModel,
}: GridRootScrollIntoViewControllerInput): GridRootScrollIntoViewController {
  return {
    resolveScrollIntoViewCommand: ({
      currentScroll,
      targetRect,
      viewportSize,
    }) => {
      const model = getScrollModel(viewportSize);
      const nextScroll = resolveGridRootScrollTo(
        model,
        resolveGridRootScrollIntoView({
          chrome,
          currentScroll,
          freeze,
          model,
          targetRect,
        }),
      );

      return createGridRootScrollCommand({
        currentScroll,
        nextScroll,
      });
    },
  };
}

export interface ResolveGridRootScrollIntoViewInput {
  chrome: RenderSurfaceChrome;
  currentScroll: GridViewportScrollSnapshot;
  freeze: Pick<FreezePaneMetrics, "height" | "width">;
  model: Pick<GridRootScrollModel, "viewportHeight" | "viewportWidth">;
  targetRect: Pick<LayoutRect, "height" | "left" | "top" | "width">;
}

export function resolveGridRootScrollIntoView({
  chrome,
  currentScroll,
  freeze,
  model,
  targetRect,
}: ResolveGridRootScrollIntoViewInput): GridViewportScrollSnapshot {
  const targetRight = targetRect.left + targetRect.width;
  const targetBottom = targetRect.top + targetRect.height;
  const visibleWidth = Math.max(
    0,
    model.viewportWidth - chrome.rowHeaderWidth - freeze.width,
  );
  const visibleHeight = Math.max(
    0,
    model.viewportHeight - chrome.columnHeaderHeight - freeze.height,
  );
  let scrollLeft = currentScroll.scrollLeft;
  let scrollTop = currentScroll.scrollTop;

  if (targetRect.left >= freeze.width) {
    const relativeLeft = targetRect.left - freeze.width;
    const relativeRight = targetRight - freeze.width;
    if (relativeLeft < scrollLeft) {
      scrollLeft = relativeLeft;
    } else if (relativeRight > scrollLeft + visibleWidth) {
      scrollLeft = relativeRight - visibleWidth;
    }
  }

  if (targetRect.top >= freeze.height) {
    const relativeTop = targetRect.top - freeze.height;
    const relativeBottom = targetBottom - freeze.height;
    if (relativeTop < scrollTop) {
      scrollTop = relativeTop;
    } else if (relativeBottom > scrollTop + visibleHeight) {
      scrollTop = relativeBottom - visibleHeight;
    }
  }

  return {
    scrollLeft: Math.max(0, scrollLeft),
    scrollTop: Math.max(0, scrollTop),
  };
}
