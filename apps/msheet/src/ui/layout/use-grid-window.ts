import { useLayoutEffect, useMemo, useReducer } from "react";
import type { GridLayoutMetrics, LayoutOverscan } from "../spreadsheet-ui-layout";
import {
  createGridRendererWindowStateInputFromSession,
  type GridRendererSession,
  type GridWindowModel,
  type GridRuntimeWindowHostStateInput,
  type GridRuntimeWindowState,
  type GridRuntimeWindowStateInput,
} from "../spreadsheet-ui-renderer";

export const DEFAULT_GRID_OVERSCAN: LayoutOverscan = {
  x: 240,
  y: 96,
};

interface UseGridWindowOptions {
  layout: GridLayoutMetrics;
  rows: number;
  cols: number;
  overscan?: LayoutOverscan;
  session: GridRendererSession;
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
  overscan = DEFAULT_GRID_OVERSCAN,
  session,
  viewportRuntime,
}: UseGridWindowOptions): GridWindowController {
  const [viewportRevision, markViewportChanged] = useReducer(
    (revision: number) => revision + 1,
    0,
  );
  const windowStateInput = createGridRendererWindowStateInputFromSession(session, {
    cols,
    layout,
    onViewportChange: markViewportChanged,
    overscan,
    rows,
  });
  const windowState = useMemo(
    () =>
      viewportRuntime.syncWindowState(windowStateInput),
    [
      cols,
      windowStateInput.freeze.frozenColumns,
      windowStateInput.freeze.frozenRows,
      windowStateInput.freeze.height,
      windowStateInput.freeze.width,
      layout,
      overscan,
      rows,
      session,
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
