import { useCallback, useLayoutEffect, useMemo, useState, type RefObject } from "react";
import { COL_HEADER_HEIGHT, ROW_HEADER_WIDTH } from "./grid-constants";
import type { FreezePaneMetrics } from "../freeze-pane-layout";
import { gridRenderController } from "../grid-render-controller";
import type { GridLayoutMetrics, GridWindow, LayoutOverscan } from "../spreadsheet-ui-layout";
import {
  createGridRootScrollController,
  createGridViewportState,
  updateGridViewportScroll,
  updateGridViewportSize,
  type GridRenderTransaction,
  type GridRootScrollController,
  type GridRootScrollSnapshot,
  type GridViewportState,
} from "../spreadsheet-ui-renderer";

export const DEFAULT_GRID_OVERSCAN: LayoutOverscan = {
  x: 240,
  y: 96,
};

interface UseGridWindowOptions {
  gridRef: RefObject<HTMLElement | null>;
  layout: GridLayoutMetrics;
  rows: number;
  cols: number;
  freeze?: Pick<FreezePaneMetrics, "frozenColumns" | "frozenRows" | "height" | "width">;
  overscan?: LayoutOverscan;
}

export function useGridWindow({
  gridRef,
  layout,
  rows,
  cols,
  freeze = { frozenColumns: 0, frozenRows: 0, height: 0, width: 0 },
  overscan = DEFAULT_GRID_OVERSCAN,
}: UseGridWindowOptions): {
  viewport: GridViewportState;
  renderTransaction: GridRenderTransaction;
  visibleWindow: GridWindow;
  scrollController: GridRootScrollController;
} {
  const [viewport, setViewport] = useState<GridViewportState>(
    createGridViewportState,
  );

  const measureViewportSize = useCallback(() => {
    const grid = gridRef.current;
    if (!grid) return;

    const rect = grid.getBoundingClientRect();
    setViewport((current) =>
      updateGridViewportSize(current, {
        width: rect.width,
        height: rect.height,
      }),
    );
  }, [gridRef]);

  const updateViewportScroll = useCallback((scroll: GridRootScrollSnapshot) => {
    setViewport((current) =>
      updateGridViewportScroll(current, scroll),
    );
  }, []);

  useLayoutEffect(() => {
    measureViewportSize();

    const handleResize = () => {
      measureViewportSize();
    };

    window.addEventListener("resize", handleResize);
    return () => {
      window.removeEventListener("resize", handleResize);
    };
  }, [measureViewportSize]);

  const viewportFallbackSize = getViewportFallbackSize();
  const windowModel = useMemo(
    () => gridRenderController.createWindowModel({
      chrome: {
        columnHeaderHeight: COL_HEADER_HEIGHT,
        rowHeaderWidth: ROW_HEADER_WIDTH,
      },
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
        onViewportScroll: updateViewportScroll,
      }),
    [updateViewportScroll],
  );

  return {
    viewport: windowModel.viewport,
    renderTransaction: windowModel.renderTransaction,
    visibleWindow: windowModel.visibleWindow,
    scrollController,
  };
}

function getViewportFallbackSize() {
  if (typeof window === "undefined") {
    return {
      width: 0,
      height: 0,
    };
  }

  return {
    width: window.innerWidth,
    height: window.innerHeight,
  };
}
