import { useLayoutEffect, useMemo, useReducer } from "react";
import type { GridLayoutMetrics, LayoutOverscan } from "../spreadsheet-ui-layout";
import {
  createGridRendererWindowStateInputFromSession,
  type GridRendererSession,
  type GridRendererWindowViewportRuntime,
  type GridWindowModel,
  syncGridRendererWindowHostState,
  syncGridRendererWindowState,
} from "../spreadsheet-ui-renderer";

interface UseGridWindowOptions {
  layout: GridLayoutMetrics;
  rows: number;
  cols: number;
  overscan?: LayoutOverscan;
  session: GridRendererSession;
  viewportRuntime: GridRendererWindowViewportRuntime;
}

export interface GridWindowController {
  model: GridWindowModel;
}

export function useGridWindowController({
  layout,
  rows,
  cols,
  overscan,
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
      syncGridRendererWindowState(viewportRuntime, windowStateInput),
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
    syncGridRendererWindowHostState(viewportRuntime, true);

    return () => {
      syncGridRendererWindowHostState(viewportRuntime, false);
    };
  }, [
    viewportRuntime,
    windowState.viewportControllerRevision,
  ]);

  return {
    model: windowState.model,
  };
}
