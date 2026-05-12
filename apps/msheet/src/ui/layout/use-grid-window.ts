import { useCallback, useLayoutEffect, useMemo, useRef, useState, type RefObject } from "react";
import { COL_HEADER_HEIGHT, ROW_HEADER_WIDTH } from "./grid-constants";
import type { FreezePaneMetrics } from "../freeze-pane-layout";
import { createGridViewportMeasurementController } from "../grid-dom-bridge";
import { gridRenderController } from "../grid-render-controller";
import type { GridLayoutMetrics, LayoutOverscan } from "../spreadsheet-ui-layout";
import {
  createGridRootScrollController,
  createGridViewportState,
  type GridRootScrollController,
  type GridRootScrollIntoViewController,
  type GridRootWheelScrollController,
  type GridViewportSizeSnapshot,
  type GridWindowModel,
  type GridViewportState,
} from "../spreadsheet-ui-renderer";

export const DEFAULT_GRID_OVERSCAN: LayoutOverscan = {
  x: 240,
  y: 96,
};

const GRID_WINDOW_CHROME = {
  columnHeaderHeight: COL_HEADER_HEIGHT,
  rowHeaderWidth: ROW_HEADER_WIDTH,
};

interface UseGridWindowOptions {
  gridRef: RefObject<HTMLElement | null>;
  layout: GridLayoutMetrics;
  rows: number;
  cols: number;
  freeze?: Pick<FreezePaneMetrics, "frozenColumns" | "frozenRows" | "height" | "width">;
  overscan?: LayoutOverscan;
}

export interface GridWindowController {
  model: GridWindowModel;
  scrollController: GridRootScrollController;
  scrollIntoViewController: GridRootScrollIntoViewController;
  wheelScrollController: GridRootWheelScrollController;
}

export function useGridWindowController({
  gridRef,
  layout,
  rows,
  cols,
  freeze = { frozenColumns: 0, frozenRows: 0, height: 0, width: 0 },
  overscan = DEFAULT_GRID_OVERSCAN,
}: UseGridWindowOptions): GridWindowController {
  const [viewport, setViewport] = useState<GridViewportState>(
    createGridViewportState,
  );
  const viewportRef = useRef(viewport);
  viewportRef.current = viewport;
  const scrollContentSize = useMemo(
    () => gridRenderController.createRootScrollContentSize({
      chrome: GRID_WINDOW_CHROME,
      freeze,
      layout,
    }),
    [
      freeze.height,
      freeze.width,
      layout,
    ],
  );
  const getRootScrollModel = useCallback(
    (viewportSize: GridViewportSizeSnapshot = viewportRef.current) =>
      gridRenderController.createRootScrollModel({
        contentSize: scrollContentSize,
        viewportSize,
      }),
    [scrollContentSize],
  );
  const rootViewportController = useMemo(
    () =>
      gridRenderController.createRootViewportController({
        getScrollModel: getRootScrollModel,
        updateViewportState: setViewport,
      }),
    [getRootScrollModel],
  );
  const wheelScrollController = useMemo(
    () =>
      gridRenderController.createRootWheelScrollController({
        getScrollModel: getRootScrollModel,
      }),
    [
      getRootScrollModel,
    ],
  );
  const scrollIntoViewController = useMemo(
    () =>
      gridRenderController.createRootScrollIntoViewController({
        chrome: GRID_WINDOW_CHROME,
        freeze,
        getScrollModel: getRootScrollModel,
      }),
    [
      freeze.height,
      freeze.width,
      getRootScrollModel,
    ],
  );
  const viewportMeasurementController = useMemo(
    () => createGridViewportMeasurementController({ gridRef }),
    [gridRef],
  );

  const measureViewportSize = useCallback(() => {
    const size = viewportMeasurementController.measureSize();
    if (!size) return;

    rootViewportController.applySize(size);
  }, [rootViewportController, viewportMeasurementController]);

  useLayoutEffect(() => {
    measureViewportSize();

    const handleResize = () => {
      measureViewportSize();
    };

    return viewportMeasurementController.attachResizeListener(handleResize);
  }, [measureViewportSize, viewportMeasurementController]);

  const viewportFallbackSize = viewportMeasurementController.getFallbackSize();
  const windowModel = useMemo(
    () => gridRenderController.createWindowModel({
      chrome: GRID_WINDOW_CHROME,
      cols,
      fallbackSize: viewportFallbackSize,
      freeze,
      layout,
      overscan,
      rows,
      viewport,
    }),
    [
      cols,
      freeze.frozenColumns,
      freeze.frozenRows,
      layout,
      overscan,
      rows,
      viewport,
      viewportFallbackSize.height,
      viewportFallbackSize.width,
    ],
  );

  const scrollController = useMemo(
    () =>
      createGridRootScrollController({
        onViewportScroll: rootViewportController.applyScroll,
      }),
    [rootViewportController],
  );

  return {
    model: windowModel,
    scrollController,
    scrollIntoViewController,
    wheelScrollController,
  };
}
