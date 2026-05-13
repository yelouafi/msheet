import { useCallback, useLayoutEffect, useMemo, useRef, useState, type RefObject } from "react";
import { COL_HEADER_HEIGHT, ROW_HEADER_WIDTH } from "./grid-constants";
import type { FreezePaneMetrics } from "../freeze-pane-layout";
import { createGridViewportMeasurementController } from "../grid-dom-bridge";
import type { GridLayoutMetrics, LayoutOverscan } from "../spreadsheet-ui-layout";
import {
  createGridViewportState,
  createGridWindowRuntimeController,
  type GridRootScrollController,
  type GridRootVirtualScrollController,
  type GridWindowModel,
  type GridWindowRuntimeController,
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
  virtualScrollController: GridRootVirtualScrollController;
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
  const getViewportState = useCallback(
    () => viewportRef.current,
    [],
  );
  const updateViewportState = useCallback(
    (update: (current: GridViewportState) => GridViewportState) => {
      const next = update(viewportRef.current);
      viewportRef.current = next;
      setViewport(next);
    },
    [],
  );
  const runtimeController = useMemo<GridWindowRuntimeController>(
    () => createGridWindowRuntimeController({
      chrome: GRID_WINDOW_CHROME,
      freeze,
      getViewportState,
      layout,
      updateViewportState,
    }),
    [
      freeze.frozenColumns,
      freeze.frozenRows,
      freeze.height,
      freeze.width,
      getViewportState,
      layout,
      updateViewportState,
    ],
  );
  const viewportMeasurementController = useMemo(
    () => createGridViewportMeasurementController({ gridRef }),
    [gridRef],
  );

  const measureViewportSize = useCallback(() => {
    const size = viewportMeasurementController.measureSize();
    if (!size) return;

    runtimeController.rootViewportController.applySize(size);
  }, [runtimeController, viewportMeasurementController]);

  useLayoutEffect(() => {
    measureViewportSize();

    const handleResize = () => {
      measureViewportSize();
    };

    return viewportMeasurementController.attachResizeListener(handleResize);
  }, [measureViewportSize, viewportMeasurementController]);

  const viewportFallbackSize = viewportMeasurementController.getFallbackSize();
  const windowModel = useMemo(
    () => runtimeController.createWindowModel({
      cols,
      fallbackSize: viewportFallbackSize,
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
      runtimeController,
      viewport,
      viewportFallbackSize.height,
      viewportFallbackSize.width,
    ],
  );

  return {
    model: windowModel,
    scrollController: runtimeController.scrollController,
    virtualScrollController: runtimeController.virtualScrollController,
  };
}
