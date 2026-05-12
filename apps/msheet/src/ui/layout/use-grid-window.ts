import { useCallback, useLayoutEffect, useMemo, useState, type RefObject } from "react";
import { COL_HEADER_HEIGHT, ROW_HEADER_WIDTH } from "./grid-constants";
import type { FreezePaneMetrics } from "../freeze-pane-layout";
import { gridRenderController } from "../grid-render-controller";
import type { GridLayoutMetrics, GridWindow, LayoutOverscan } from "../spreadsheet-ui-layout";
import {
  createGridRootScrollController,
  type GridRenderTransaction,
  type GridRootScrollController,
  type GridRootScrollSnapshot,
} from "../spreadsheet-ui-renderer";
import type { GridViewportState } from "./grid-viewport-state";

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
  measureViewport: () => void;
} {
  const [viewport, setViewport] = useState<GridViewportState>({
    scrollLeft: 0,
    scrollTop: 0,
    width: 0,
    height: 0,
  });

  const measureViewport = useCallback(() => {
    const grid = gridRef.current;
    if (!grid) return;

    const rect = grid.getBoundingClientRect();
    const next: GridViewportState = {
      scrollLeft: grid.scrollLeft,
      scrollTop: grid.scrollTop,
      width: rect.width,
      height: rect.height,
    };

    setViewport((current) =>
      current.scrollLeft === next.scrollLeft &&
      current.scrollTop === next.scrollTop &&
      current.width === next.width &&
      current.height === next.height
        ? current
        : next,
    );
  }, [gridRef]);

  const updateViewportScroll = useCallback((scroll: GridRootScrollSnapshot) => {
    setViewport((current) =>
      current.scrollLeft === scroll.scrollLeft &&
      current.scrollTop === scroll.scrollTop
        ? current
        : {
            ...current,
            scrollLeft: scroll.scrollLeft,
            scrollTop: scroll.scrollTop,
          },
    );
  }, []);

  useLayoutEffect(() => {
    measureViewport();

    const handleResize = () => {
      measureViewport();
    };

    window.addEventListener("resize", handleResize);
    return () => {
      window.removeEventListener("resize", handleResize);
    };
  }, [measureViewport]);

  const resolvedViewport = useMemo(() => {
    const fallbackWidth = typeof window === "undefined" ? 0 : window.innerWidth;
    const fallbackHeight = typeof window === "undefined" ? 0 : window.innerHeight;

    return {
      ...viewport,
      width: viewport.width || fallbackWidth,
      height: viewport.height || fallbackHeight,
    };
  }, [viewport]);

  const renderTransaction = useMemo(
    () => gridRenderController.buildRenderTransaction({
      chrome: {
        columnHeaderHeight: COL_HEADER_HEIGHT,
        rowHeaderWidth: ROW_HEADER_WIDTH,
      },
      freeze,
      layout,
      overscan,
      viewport: resolvedViewport,
    }),
    [
      freeze.frozenColumns,
      freeze.frozenRows,
      layout,
      overscan,
      resolvedViewport,
    ],
  );

  const visibleWindow = useMemo(
    () => getPrimaryVisibleWindow(renderTransaction) ?? {
      rowStart: 0,
      rowEnd: Math.max(0, rows - 1),
      colStart: 0,
      colEnd: Math.max(0, cols - 1),
    },
    [cols, renderTransaction, rows],
  );

  const scrollController = useMemo(
    () =>
      createGridRootScrollController({
        onViewportScroll: updateViewportScroll,
      }),
    [updateViewportScroll],
  );

  return {
    viewport: resolvedViewport,
    renderTransaction,
    visibleWindow,
    scrollController,
    measureViewport,
  };
}

function getPrimaryVisibleWindow(transaction: GridRenderTransaction): GridWindow | null {
  return transaction.cellPanes.find((pane) => pane.id === "body")?.window ?? null;
}
