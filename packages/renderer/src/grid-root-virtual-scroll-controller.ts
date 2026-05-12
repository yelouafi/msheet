import type { LayoutRect } from "@msheet/grid-layout";
import type { GridViewportScrollSnapshot } from "./grid-client-point";
import {
  createGridRootScrollCommand,
  isSameGridRootScroll,
  type GridRootScrollCommand,
} from "./grid-root-scroll-command";
import { resolveGridRootScrollIntoView } from "./grid-root-scroll-into-view-controller";
import {
  resolveGridRootScrollBy,
  resolveGridRootScrollTo,
  type GridRootScrollModel,
} from "./grid-root-scroll-model";
import {
  getGridRootWheelScrollDelta,
  type GridRootWheelScrollIntent,
} from "./grid-root-wheel-scroll-controller";
import type { GridViewportSizeSnapshot } from "./grid-viewport-state";
import type {
  FreezePaneMetrics,
  RenderSurfaceChrome,
} from "./transaction";

export interface GridRootVirtualScrollController {
  getCurrentScroll: () => GridViewportScrollSnapshot;
  resolveHostScrollCommand: (
    input: GridRootVirtualScrollHostScrollInput,
  ) => GridRootScrollCommand;
  resolveScrollIntoViewCommand: (
    input: GridRootVirtualScrollIntoViewInput,
  ) => GridRootScrollCommand;
  resolveScrollToCommand: (
    input: GridRootVirtualScrollToInput,
  ) => GridRootScrollCommand;
  resolveWheelScrollCommand: (
    input: GridRootVirtualScrollWheelInput,
  ) => GridRootScrollCommand;
}

export interface GridRootVirtualScrollControllerInput {
  chrome: RenderSurfaceChrome;
  freeze: Pick<FreezePaneMetrics, "height" | "width">;
  getCurrentScroll: () => GridViewportScrollSnapshot;
  getScrollModel: (
    viewportSize?: GridViewportSizeSnapshot,
  ) => GridRootScrollModel;
  lineHeight?: number;
  pageScrollRatio?: number;
}

export interface GridRootVirtualScrollHostScrollInput {
  scroll: GridViewportScrollSnapshot;
  viewportSize?: GridViewportSizeSnapshot;
}

export interface GridRootVirtualScrollIntoViewInput {
  targetRect: Pick<LayoutRect, "height" | "left" | "top" | "width">;
  viewportSize?: GridViewportSizeSnapshot;
}

export interface GridRootVirtualScrollToInput {
  scroll: GridViewportScrollSnapshot;
  viewportSize?: GridViewportSizeSnapshot;
}

export interface GridRootVirtualScrollWheelInput {
  viewportSize?: GridViewportSizeSnapshot;
  wheel: GridRootWheelScrollIntent;
}

export function createGridRootVirtualScrollController({
  chrome,
  freeze,
  getCurrentScroll,
  getScrollModel,
  lineHeight,
  pageScrollRatio,
}: GridRootVirtualScrollControllerInput): GridRootVirtualScrollController {
  const resolveScrollToCommand = ({
    scroll,
    viewportSize,
  }: GridRootVirtualScrollToInput) => {
    const currentScroll = getCurrentScroll();
    const model = getScrollModel(viewportSize);
    return createGridRootScrollCommand({
      currentScroll,
      nextScroll: resolveGridRootScrollTo(model, scroll),
    });
  };

  return {
    getCurrentScroll,
    resolveHostScrollCommand: ({ scroll, viewportSize }) => {
      const currentScroll = getCurrentScroll();
      const model = getScrollModel(viewportSize);
      const nextScroll = resolveGridRootScrollTo(model, scroll);
      if (
        isSameGridRootScroll(currentScroll, nextScroll) &&
        isSameGridRootScroll(scroll, nextScroll)
      ) {
        return {
          type: "none",
        };
      }

      return {
        scroll: nextScroll,
        type: "apply-scroll",
      };
    },
    resolveScrollIntoViewCommand: ({ targetRect, viewportSize }) => {
      const currentScroll = getCurrentScroll();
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
    resolveScrollToCommand,
    resolveWheelScrollCommand: ({ viewportSize, wheel }) => {
      const currentScroll = getCurrentScroll();
      const model = getScrollModel(viewportSize);
      const nextScroll = resolveGridRootScrollBy(
        model,
        currentScroll,
        getGridRootWheelScrollDelta({
          lineHeight,
          model,
          pageScrollRatio,
          wheel,
        }),
      );

      return createGridRootScrollCommand({
        currentScroll,
        nextScroll,
      });
    },
  };
}
