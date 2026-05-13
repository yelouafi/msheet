import { useLayoutEffect, useMemo, useReducer } from "react";
import { COL_HEADER_HEIGHT, ROW_HEADER_WIDTH } from "./grid-constants";
import type { FreezePaneMetrics } from "../freeze-pane-layout";
import type { GridLayoutMetrics, LayoutOverscan } from "../spreadsheet-ui-layout";
import {
  type GridWindowModel,
  type GridRuntimeWindowHostStateInput,
  type GridRuntimeWindowState,
  type GridRuntimeWindowStateInput,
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
  const [viewportRevision, markViewportChanged] = useReducer(
    (revision: number) => revision + 1,
    0,
  );
  const windowState = useMemo(
    () =>
      viewportRuntime.syncWindowState({
        chrome: GRID_WINDOW_CHROME,
        cols,
        freeze,
        layout,
        onViewportChange: markViewportChanged,
        overscan,
        rows,
      }),
    [
      cols,
      freeze.frozenColumns,
      freeze.frozenRows,
      freeze.height,
      freeze.width,
      layout,
      overscan,
      rows,
      viewportRevision,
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
