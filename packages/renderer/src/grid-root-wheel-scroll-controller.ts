import type { GridViewportScrollSnapshot } from "./grid-client-point";
import {
  createGridRootScrollCommand,
  type GridRootScrollCommand,
} from "./grid-root-scroll-command";
import {
  resolveGridRootScrollBy,
  type GridRootScrollDelta,
  type GridRootScrollModel,
} from "./grid-root-scroll-model";

export type GridRootWheelDeltaMode = "line" | "page" | "pixel";

export interface GridRootWheelScrollController {
  resolveWheelScroll: (
    input: GridRootWheelScrollControllerResolveInput,
  ) => GridViewportScrollSnapshot;
  resolveWheelScrollCommand: (
    input: GridRootWheelScrollControllerResolveInput,
  ) => GridRootScrollCommand;
}

export interface GridRootWheelScrollControllerInput {
  getScrollModel: () => GridRootScrollModel;
  lineHeight?: number;
  pageScrollRatio?: number;
}

export interface GridRootWheelScrollControllerResolveInput {
  currentScroll: GridViewportScrollSnapshot;
  wheel: GridRootWheelScrollIntent;
}

export interface GridRootWheelScrollIntent {
  deltaMode?: GridRootWheelDeltaMode;
  deltaX: number;
  deltaY: number;
  shiftKey?: boolean;
}

const DEFAULT_GRID_ROOT_WHEEL_LINE_HEIGHT = 40;
const DEFAULT_GRID_ROOT_WHEEL_PAGE_SCROLL_RATIO = 0.9;

export function createGridRootWheelScrollController({
  getScrollModel,
  lineHeight = DEFAULT_GRID_ROOT_WHEEL_LINE_HEIGHT,
  pageScrollRatio = DEFAULT_GRID_ROOT_WHEEL_PAGE_SCROLL_RATIO,
}: GridRootWheelScrollControllerInput): GridRootWheelScrollController {
  const resolveWheelScroll = ({
    currentScroll,
    wheel,
  }: GridRootWheelScrollControllerResolveInput) => {
    const model = getScrollModel();
    return resolveGridRootScrollBy(
      model,
      currentScroll,
      getGridRootWheelScrollDelta({
        lineHeight,
        model,
        pageScrollRatio,
        wheel,
      }),
    );
  };

  return {
    resolveWheelScroll,
    resolveWheelScrollCommand: (input) => createGridRootScrollCommand({
      currentScroll: input.currentScroll,
      nextScroll: resolveWheelScroll(input),
    }),
  };
}

export interface GridRootWheelScrollDeltaInput {
  lineHeight?: number;
  model: GridRootScrollModel;
  pageScrollRatio?: number;
  wheel: GridRootWheelScrollIntent;
}

export function getGridRootWheelScrollDelta({
  lineHeight = DEFAULT_GRID_ROOT_WHEEL_LINE_HEIGHT,
  model,
  pageScrollRatio = DEFAULT_GRID_ROOT_WHEEL_PAGE_SCROLL_RATIO,
  wheel,
}: GridRootWheelScrollDeltaInput): GridRootScrollDelta {
  const deltaMode = wheel.deltaMode ?? "pixel";
  const deltaLeftFactor = getGridRootWheelDeltaFactor({
    deltaMode,
    lineHeight,
    pageSize: model.viewportWidth,
    pageScrollRatio,
  });
  const deltaTopFactor = getGridRootWheelDeltaFactor({
    deltaMode,
    lineHeight,
    pageSize: model.viewportHeight,
    pageScrollRatio,
  });
  let deltaLeft = wheel.deltaX * deltaLeftFactor;
  let deltaTop = wheel.deltaY * deltaTopFactor;

  if (wheel.shiftKey && deltaLeft === 0 && deltaTop !== 0) {
    deltaLeft = deltaTop;
    deltaTop = 0;
  }

  return {
    deltaLeft,
    deltaTop,
  };
}

interface GridRootWheelDeltaFactorInput {
  deltaMode: GridRootWheelDeltaMode;
  lineHeight: number;
  pageScrollRatio: number;
  pageSize: number;
}

function getGridRootWheelDeltaFactor({
  deltaMode,
  lineHeight,
  pageScrollRatio,
  pageSize,
}: GridRootWheelDeltaFactorInput): number {
  switch (deltaMode) {
    case "line":
      return lineHeight;
    case "page":
      return pageSize * pageScrollRatio;
    case "pixel":
      return 1;
  }
}
