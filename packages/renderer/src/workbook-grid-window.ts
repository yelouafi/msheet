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

// Presentation commits retain content identity. Keep bounded zoom variants so a
// return to a painted scale can reuse both its geometry and canvas projections.
const layouts = new WeakMap<object, Map<string, GridLayoutMetrics>>();

export function createWorkbookGridWindow(snapshot: WorkbookSessionSnapshot, viewport: GridViewportState, options: WorkbookGridWindowOptions = {}) {
  return createGridWindowModel({...createWorkbookGridWindowInput(snapshot, options), viewport: {...viewport}});
}

const MAX_LAYOUT_VARIANTS = 4;

/** All worksheet geometry comes from the same captured semantic version. */
export function createWorkbookGridWindowInput(snapshot: WorkbookSessionSnapshot, options: WorkbookGridWindowOptions = {}): WorkbookGridWindowInput {
  const sheet = snapshot.workbook.sheet(snapshot.activeSheetId);
  const zoom = sheet.zoom / 100;
  if (!Number.isFinite(zoom) || zoom <= 0) throw new RangeError("Grid zoom must be positive and finite.");
  let variants = layouts.get(snapshot.workbook.contentIdentity);
  if (!variants) {variants = new Map(); layouts.set(snapshot.workbook.contentIdentity, variants);}
  const key = JSON.stringify([sheet.id, zoom]);
  let layout = variants.get(key);
  if (layout) {variants.delete(key); variants.set(key, layout);}
  else {
    layout = createGridRendererLayoutMetrics(sheet.rows, sheet.columns, sheet, zoom);
    Object.freeze(layout.rowBoundaries); Object.freeze(layout.columnBoundaries); Object.freeze(layout);
    // Layouts hold per-row boundary arrays; keep only the most recently used few zoom/sheet variants.
    if (variants.size >= MAX_LAYOUT_VARIANTS) variants.delete(variants.keys().next().value!);
    variants.set(key, layout);
  }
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
