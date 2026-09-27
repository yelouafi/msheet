import {resolveGridOutlineChrome} from "./outline-controls-view-model";
import type { WorkbookSessionSnapshot } from "@msheet/session";
import { createGridWindowModel } from "./grid-window-model";
import type { GridViewportState } from "./grid-viewport-state";
import type { GridLayoutMetrics, LayoutOverscan } from "@msheet/grid-layout";
import { createGridRendererLayoutMetrics } from "./grid-layout-metrics";
import { DEFAULT_GRID_RENDER_SURFACE_CHROME, getFreezePaneMetrics,
  type FreezePaneMetrics, type GridRenderTransactionOptions, type RenderSurfaceChrome } from "./transaction";

export interface WorkbookGridWindowOptions {
  readonly chrome?: RenderSurfaceChrome;
  readonly onViewportChange?: () => void;
  readonly overscan?: LayoutOverscan;
  readonly splitPane?: GridRenderTransactionOptions["splitPane"];
  readonly splitPaneSheetId?: string;
  readonly zoom?: number;
  readonly showHeadings?: boolean;
}

export interface WorkbookGridWindowInput {
  activeSheetId: string;
  chrome: RenderSurfaceChrome;
  cols: number;
  freeze: FreezePaneMetrics;
  layout: GridLayoutMetrics;
  onViewportChange?: () => void;
  overscan?: LayoutOverscan;
  rows: number;
  splitPane?: GridRenderTransactionOptions["splitPane"];
  splitPaneSheetId?: string;
}

const DEFAULT_WORKBOOK_GRID_WINDOW_OVERSCAN: LayoutOverscan = {x: 240, y: 96};

const layouts = new WeakMap<WorkbookSessionSnapshot["workbook"], {sheetId: string; zoom: number; layout: GridLayoutMetrics}>();

export function createWorkbookGridWindow(snapshot: WorkbookSessionSnapshot, viewport: GridViewportState, options: WorkbookGridWindowOptions = {}) {
  return createGridWindowModel({...createWorkbookGridWindowInput(snapshot, options), viewport: {...viewport}});
}

/** All worksheet geometry comes from the same captured semantic version. */
export function createWorkbookGridWindowInput(snapshot: WorkbookSessionSnapshot, options: WorkbookGridWindowOptions = {}): WorkbookGridWindowInput {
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
    overscan: options.overscan ?? DEFAULT_WORKBOOK_GRID_WINDOW_OVERSCAN,
    onViewportChange: options.onViewportChange, splitPane: options.splitPane, splitPaneSheetId: options.splitPaneSheetId};
}
