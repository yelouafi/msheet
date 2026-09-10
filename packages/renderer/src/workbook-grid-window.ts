import {resolveGridOutlineChrome} from "./outline-controls-view-model";
import type { WorkbookSessionSnapshot } from "@msheet/session";
import { createGridWindowModel } from "./grid-window-model";
import type { GridViewportState } from "./grid-viewport-state";
import type { GridLayoutMetrics } from "@msheet/grid-layout";
import { createGridRendererLayoutMetrics } from "./grid-layout-metrics";
import { DEFAULT_GRID_RENDER_SURFACE_CHROME, getFreezePaneMetrics } from "./transaction";
import { DEFAULT_GRID_RENDER_WINDOW_OVERSCAN, type GridRendererWindowStateInput,
  type CreateGridRendererWindowStateInputFromSessionOptions } from "./grid-renderer-session";

export type WorkbookGridWindowOptions = Pick<CreateGridRendererWindowStateInputFromSessionOptions,
  "chrome" | "onViewportChange" | "overscan" | "splitPane" | "splitPaneSheetId"> & {readonly zoom?: number; readonly showHeadings?: boolean};

const layouts = new WeakMap<WorkbookSessionSnapshot["workbook"], {sheetId: string; zoom: number; layout: GridLayoutMetrics}>();

export function createWorkbookGridWindow(snapshot: WorkbookSessionSnapshot, viewport: GridViewportState, options: WorkbookGridWindowOptions = {}) {
  return createGridWindowModel({...createWorkbookGridWindowInput(snapshot, options), viewport: {...viewport}});
}

/** All worksheet geometry comes from the same captured semantic version. */
export function createWorkbookGridWindowInput(snapshot: WorkbookSessionSnapshot, options: WorkbookGridWindowOptions = {}): GridRendererWindowStateInput {
  const zoom = options.zoom ?? 1;
  if (!Number.isFinite(zoom) || zoom <= 0) throw new RangeError("Grid zoom must be positive and finite.");
  const sheet = snapshot.workbook.sheet(snapshot.activeSheetId);
  let cached = layouts.get(snapshot.workbook);
  if (!cached || cached.sheetId !== sheet.id || cached.zoom !== zoom) {
    const layout = createGridRendererLayoutMetrics(sheet.rows, sheet.columns, sheet, zoom);
    Object.freeze(layout.rowBoundaries); Object.freeze(layout.columnBoundaries); Object.freeze(layout);
    cached = {sheetId: sheet.id, zoom, layout}; layouts.set(snapshot.workbook, cached);
  }
  const layout = cached.layout;
  const resolvedChrome = resolveGridOutlineChrome(options.chrome ?? {
    rowHeaderWidth: DEFAULT_GRID_RENDER_SURFACE_CHROME.rowHeaderWidth * zoom,
    columnHeaderHeight: DEFAULT_GRID_RENDER_SURFACE_CHROME.columnHeaderHeight * zoom,
  }, sheet.rowGroups, sheet.columnGroups);
  const chrome = options.showHeadings === false ? {...resolvedChrome,
    rowHeaderWidth: 0, columnHeaderHeight: 0, rowOutlineGutterWidth: 0, columnOutlineGutterHeight: 0} : resolvedChrome;
  return {activeSheetId: sheet.id, rows: sheet.rows, cols: sheet.columns, layout,
    freeze: getFreezePaneMetrics(layout, {frozenRows: sheet.frozenRows, frozenColumns: sheet.frozenColumns}),
    chrome,
    overscan: options.overscan ?? DEFAULT_GRID_RENDER_WINDOW_OVERSCAN,
    onViewportChange: options.onViewportChange, splitPane: options.splitPane, splitPaneSheetId: options.splitPaneSheetId};
}
