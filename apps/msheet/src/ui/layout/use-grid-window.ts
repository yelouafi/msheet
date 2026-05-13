import { useCallback, useLayoutEffect, useMemo, useRef, useState } from "react";
import { COL_HEADER_HEIGHT, ROW_HEADER_WIDTH } from "./grid-constants";
import type { FreezePaneMetrics } from "../freeze-pane-layout";
import type { GridLayoutMetrics, LayoutOverscan } from "../spreadsheet-ui-layout";
import {
  createGridViewportState,
  type GridWindowModel,
  type GridRuntimeWindowHostStateInput,
  type GridRuntimeWindowState,
  type GridRuntimeWindowStateInput,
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
  layout: GridLayoutMetrics;
  rows: number;
  cols: number;
  freeze?: Pick<FreezePaneMetrics, "frozenColumns" | "frozenRows" | "height" | "width">;
  overscan?: LayoutOverscan;
  viewportRuntime: GridWindowViewportRuntime;
}

export interface GridWindowViewportRuntime {
  syncWindowHostState: (input: GridRuntimeWindowHostStateInput) => void;
  syncWindowState: (
    input: GridRuntimeWindowStateInput,
  ) => GridRuntimeWindowState;
}

export interface GridWindowController {
  model: GridWindowModel;
}

export function useGridWindowController({
  layout,
  rows,
  cols,
  freeze = { frozenColumns: 0, frozenRows: 0, height: 0, width: 0 },
  overscan = DEFAULT_GRID_OVERSCAN,
  viewportRuntime,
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
  const windowState = useMemo(
    () =>
      viewportRuntime.syncWindowState({
        chrome: GRID_WINDOW_CHROME,
        cols,
        freeze,
        getViewportState,
        layout,
        overscan,
        rows,
        updateViewportState,
        viewport,
      }),
    [
      cols,
      freeze.frozenColumns,
      freeze.frozenRows,
      freeze.height,
      freeze.width,
      getViewportState,
      layout,
      overscan,
      rows,
      updateViewportState,
      viewport,
      viewportRuntime,
    ],
  );
  useLayoutEffect(() => {
    viewportRuntime.syncWindowHostState({
      attached: true,
    });

    return () => {
      viewportRuntime.syncWindowHostState({
        attached: false,
      });
    };
  }, [
    viewportRuntime,
    windowState.viewportControllerRevision,
  ]);

  return {
    model: windowState.model,
  };
}
