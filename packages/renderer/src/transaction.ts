import {
  getVisibleAxisWindow,
  getVisibleGridWindow,
  type AxisWindow,
  type GridLayoutMetrics,
  type GridWindow,
  type LayoutOverscan,
  type LayoutRect,
  type LayoutViewport,
} from "@msheet/grid-layout";
import {
  createGridSplitPaneViewModel,
  getGridSplitPaneAtPoint,
  type GridSplitPaneId,
  type GridSplitPanePreference,
  type GridSplitPaneScrollPositions,
  type GridSplitPaneViewModel,
} from "./split-pane-view-model";

export interface RenderViewport {
  scrollLeft: number;
  scrollTop: number;
  width: number;
  height: number;
}

export interface RenderSurfaceChrome {
  rowHeaderWidth: number;
  columnHeaderHeight: number;
  rowOutlineGutterWidth?: number;
  columnOutlineGutterHeight?: number;
}

export const DEFAULT_GRID_RENDER_SURFACE_CHROME: RenderSurfaceChrome = {
  columnHeaderHeight: 24,
  rowHeaderWidth: 50,
};

export interface FreezePaneState {
  frozenRows: number;
  frozenColumns: number;
}

export interface FreezePaneMetrics extends FreezePaneState {
  height: number;
  width: number;
}

export type CellRenderPaneId =
  | "corner"
  | "frozen-rows"
  | "frozen-columns"
  | "body"
  | `split:${GridSplitPaneId}`;

export interface CellRenderPane {
  id: CellRenderPaneId;
  frozenColumns: boolean;
  frozenRows: boolean;
  sheetViewport: LayoutViewport;
  splitPaneId?: GridSplitPaneId;
  viewportRect: LayoutRect;
  window: GridWindow;
}

export interface AxisRenderWindow {
  start: number;
  end: number;
}

export interface AxisHeaderRenderPane {
  axis: "column" | "row";
  frozen: boolean;
  sheetOffset: number;
  viewportRect: LayoutRect;
  window: AxisRenderWindow;
}

export interface GridRenderTransaction {
  cellPanes: CellRenderPane[];
  chrome?: RenderSurfaceChrome;
  columnHeaderPanes: AxisHeaderRenderPane[];
  cornerHeaderRect: LayoutRect;
  freeze: FreezePaneMetrics;
  rowHeaderPanes: AxisHeaderRenderPane[];
  sheetSurfaceRect: LayoutRect;
  splitPane?: GridSplitPaneViewModel;
  viewport: RenderViewport;
}

export interface SheetOverlayRenderGeometry {
  clipBounds: LayoutRect;
  paneId: CellRenderPaneId;
  rect: LayoutRect;
  stickyLeftOffset?: number;
  stickyTopOffset?: number;
  stickyX: boolean;
  stickyY: boolean;
  visibleRect: LayoutRect | null;
}

export interface SheetOverlayRenderGeometryOptions {
  anchorRect?: LayoutRect;
}

export interface SheetPoint {
  x: number;
  y: number;
}

export interface SheetPointMappingOptions {
  viewport?: Pick<RenderViewport, "scrollLeft" | "scrollTop">;
}

export interface GridRenderTransactionOptions {
  chrome: RenderSurfaceChrome;
  freeze?: Partial<FreezePaneState> | null;
  layout: GridLayoutMetrics;
  overscan?: LayoutOverscan;
  splitPane?: {
    activePaneId?: GridSplitPaneId | null;
    preference?: Partial<GridSplitPanePreference> | null;
    scrolls?: GridSplitPaneScrollPositions;
  } | null;
  viewport: RenderViewport;
}

const DEFAULT_OVERSCAN: LayoutOverscan = { x: 0, y: 0 };

export function buildGridRenderTransaction({
  chrome,
  freeze: freezeState,
  layout,
  overscan = DEFAULT_OVERSCAN,
  splitPane: splitPaneState,
  viewport,
}: GridRenderTransactionOptions): GridRenderTransaction {
  const freeze = getFreezePaneMetrics(layout, freezeState);
  const sheetSurfaceRect = getSheetSurfaceRect(viewport, chrome);
  const splitPane = createGridSplitPaneViewModel({
    activePaneId: splitPaneState?.activePaneId,
    preference: freeze.width > 0 || freeze.height > 0
      ? null
      : splitPaneState?.preference,
    scrolls: splitPaneState?.scrolls,
    sheetSurfaceRect,
  });
  const bodyWidth = Math.max(0, sheetSurfaceRect.width - freeze.width);
  const bodyHeight = Math.max(0, sheetSurfaceRect.height - freeze.height);
  const cellPanes: CellRenderPane[] = [];

  if (splitPane.enabled) {
    for (const pane of splitPane.panes) {
      pushPane(cellPanes, {
        id: `split:${pane.id}`,
        frozenColumns: false,
        frozenRows: false,
        layout,
        overscan,
        sheetViewport: {
          left: clampPaneScroll(pane.scroll.scrollLeft, layout.width, pane.rect.width),
          top: clampPaneScroll(pane.scroll.scrollTop, layout.height, pane.rect.height),
          width: pane.rect.width,
          height: pane.rect.height,
        },
        splitPaneId: pane.id,
        viewportRect: pane.rect,
      });
    }

    return {
      cellPanes,
      chrome: { ...chrome },
      columnHeaderPanes: getSplitColumnHeaderPanes({
        chrome,
        layout,
        overscan,
        splitPane,
      }),
      cornerHeaderRect: {
        left: 0,
        top: 0,
        width: chrome.rowHeaderWidth,
        height: chrome.columnHeaderHeight,
      },
      freeze,
      rowHeaderPanes: getSplitRowHeaderPanes({
        chrome,
        layout,
        overscan,
        splitPane,
      }),
      sheetSurfaceRect,
      splitPane,
      viewport: { ...viewport },
    };
  }

  pushPane(cellPanes, {
    id: "body",
    frozenColumns: false,
    frozenRows: false,
    layout,
    overscan,
    sheetViewport: {
      left: viewport.scrollLeft + freeze.width,
      top: viewport.scrollTop + freeze.height,
      width: bodyWidth,
      height: bodyHeight,
    },
    splitPaneId: "single",
    viewportRect: {
      left: chrome.rowHeaderWidth + freeze.width,
      top: chrome.columnHeaderHeight + freeze.height,
      width: bodyWidth,
      height: bodyHeight,
    },
  });

  pushPane(cellPanes, {
    id: "frozen-rows",
    frozenColumns: false,
    frozenRows: true,
    layout,
    overscan,
    rowWindow: frozenAxisWindow(freeze.frozenRows),
    sheetViewport: {
      left: viewport.scrollLeft + freeze.width,
      top: 0,
      width: bodyWidth,
      height: freeze.height,
    },
    splitPaneId: "single",
    viewportRect: {
      left: chrome.rowHeaderWidth + freeze.width,
      top: chrome.columnHeaderHeight,
      width: bodyWidth,
      height: freeze.height,
    },
  });

  pushPane(cellPanes, {
    id: "frozen-columns",
    frozenColumns: true,
    frozenRows: false,
    colWindow: frozenAxisWindow(freeze.frozenColumns),
    layout,
    overscan,
    sheetViewport: {
      left: 0,
      top: viewport.scrollTop + freeze.height,
      width: freeze.width,
      height: bodyHeight,
    },
    splitPaneId: "single",
    viewportRect: {
      left: chrome.rowHeaderWidth,
      top: chrome.columnHeaderHeight + freeze.height,
      width: freeze.width,
      height: bodyHeight,
    },
  });

  pushPane(cellPanes, {
    id: "corner",
    frozenColumns: true,
    frozenRows: true,
    colWindow: frozenAxisWindow(freeze.frozenColumns),
    layout,
    overscan,
    rowWindow: frozenAxisWindow(freeze.frozenRows),
    sheetViewport: {
      left: 0,
      top: 0,
      width: freeze.width,
      height: freeze.height,
    },
    splitPaneId: "single",
    viewportRect: {
      left: chrome.rowHeaderWidth,
      top: chrome.columnHeaderHeight,
      width: freeze.width,
      height: freeze.height,
    },
  });

  return {
    cellPanes,
    chrome: { ...chrome },
    columnHeaderPanes: getColumnHeaderPanes({
      bodyWidth,
      chrome,
      freeze,
      layout,
      overscan,
      viewport,
    }),
    cornerHeaderRect: {
      left: 0,
      top: 0,
      width: chrome.rowHeaderWidth,
      height: chrome.columnHeaderHeight,
    },
    freeze,
    rowHeaderPanes: getRowHeaderPanes({
      bodyHeight,
      chrome,
      freeze,
      layout,
      overscan,
      viewport,
    }),
    sheetSurfaceRect,
    splitPane,
    viewport: { ...viewport },
  };
}

export function getFreezePaneMetrics(
  layout: GridLayoutMetrics,
  state: Partial<FreezePaneState> | null | undefined = null,
): FreezePaneMetrics {
  const frozenRows = normalizeFreezePaneCount(
    state?.frozenRows ?? 0,
    Math.max(0, layout.rowBoundaries.length - 1),
  );
  const frozenColumns = normalizeFreezePaneCount(
    state?.frozenColumns ?? 0,
    Math.max(0, layout.columnBoundaries.length - 1),
  );

  return {
    frozenColumns,
    frozenRows,
    height: frozenRows > 0 ? layout.rowBoundaries[frozenRows] ?? 0 : 0,
    width: frozenColumns > 0 ? layout.columnBoundaries[frozenColumns] ?? 0 : 0,
  };
}

export function getSheetOverlayRenderGeometry(
  transaction: GridRenderTransaction,
  rect: LayoutRect,
  options: SheetOverlayRenderGeometryOptions = {},
): SheetOverlayRenderGeometry | null {
  const pane = getSheetOverlayPane(transaction, options.anchorRect ?? rect);
  if (!pane) return null;

  const adjustedRect = getSheetPaneAdjustedRect(transaction, pane, rect);
  const clipBounds = getSheetPaneClipBounds(transaction, pane);
  const multiViewport = transaction.splitPane?.enabled === true;

  return {
    clipBounds,
    paneId: pane.id,
    rect: adjustedRect,
    stickyLeftOffset: pane.frozenColumns ? transaction.viewport.scrollLeft : undefined,
    stickyTopOffset: pane.frozenRows ? transaction.viewport.scrollTop : undefined,
    stickyX: pane.frozenColumns,
    stickyY: pane.frozenRows,
    visibleRect: multiViewport
      ? adjustedRect
      : clipLayoutRect(adjustedRect, clipBounds),
  };
}

export function getSheetPointFromSurfacePoint(
  transaction: GridRenderTransaction,
  surfaceX: number,
  surfaceY: number,
  options: SheetPointMappingOptions = {},
): SheetPoint {
  const splitPane = transaction.splitPane;
  if (splitPane?.enabled) {
    const gridPoint = {
      x: surfaceX + transaction.sheetSurfaceRect.left,
      y: surfaceY + transaction.sheetSurfaceRect.top,
    };
    const splitViewport = getGridSplitPaneAtPoint(splitPane, gridPoint);
    const pane = splitViewport
      ? transaction.cellPanes.find((candidate) => candidate.splitPaneId === splitViewport.id)
      : transaction.cellPanes.find(
          (candidate) => candidate.splitPaneId === splitPane.activePaneId,
        );
    if (pane) {
      return {
        x: pane.sheetViewport.left + gridPoint.x - pane.viewportRect.left,
        y: pane.sheetViewport.top + gridPoint.y - pane.viewportRect.top,
      };
    }
  }

  const viewport = options.viewport ?? transaction.viewport;

  return {
    x: surfaceX < transaction.freeze.width
      ? surfaceX
      : surfaceX + viewport.scrollLeft,
    y: surfaceY < transaction.freeze.height
      ? surfaceY
      : surfaceY + viewport.scrollTop,
  };
}

export function getSheetOverlayPane(
  transaction: GridRenderTransaction,
  rect: LayoutRect,
): CellRenderPane | null {
  const splitPane = transaction.splitPane;
  if (splitPane?.enabled) {
    return transaction.cellPanes.find(
      (pane) => pane.splitPaneId === splitPane.activePaneId,
    ) ?? transaction.cellPanes[0] ?? null;
  }

  const frozenColumns = isRectInFrozenAxis(rect.left, rect.width, transaction.freeze.width);
  const frozenRows = isRectInFrozenAxis(rect.top, rect.height, transaction.freeze.height);

  return transaction.cellPanes.find((pane) =>
    pane.frozenColumns === frozenColumns && pane.frozenRows === frozenRows
  ) ?? null;
}

export function getSheetPaneAdjustedRect(
  transaction: GridRenderTransaction,
  pane: Pick<CellRenderPane, "frozenColumns" | "frozenRows">,
  rect: LayoutRect,
): LayoutRect {
  return {
    ...rect,
    left: pane.frozenColumns ? transaction.viewport.scrollLeft + rect.left : rect.left,
    top: pane.frozenRows ? transaction.viewport.scrollTop + rect.top : rect.top,
  };
}

export function getSheetPaneClipBounds(
  transaction: GridRenderTransaction,
  pane: Pick<CellRenderPane, "frozenColumns" | "frozenRows" | "sheetViewport">,
): LayoutRect {
  return {
    left: pane.frozenColumns
      ? transaction.viewport.scrollLeft + pane.sheetViewport.left
      : pane.sheetViewport.left,
    top: pane.frozenRows
      ? transaction.viewport.scrollTop + pane.sheetViewport.top
      : pane.sheetViewport.top,
    width: pane.sheetViewport.width,
    height: pane.sheetViewport.height,
  };
}

export function clipLayoutRect(rect: LayoutRect, clipBounds: LayoutRect): LayoutRect | null {
  const left = Math.max(rect.left, clipBounds.left);
  const top = Math.max(rect.top, clipBounds.top);
  const right = Math.min(rect.left + rect.width, clipBounds.left + clipBounds.width);
  const bottom = Math.min(rect.top + rect.height, clipBounds.top + clipBounds.height);

  if (right <= left || bottom <= top) return null;

  return {
    left,
    top,
    width: right - left,
    height: bottom - top,
  };
}

interface PaneOptions {
  colWindow?: AxisWindow | null;
  frozenColumns: boolean;
  frozenRows: boolean;
  id: CellRenderPaneId;
  layout: GridLayoutMetrics;
  overscan: LayoutOverscan;
  rowWindow?: AxisWindow | null;
  sheetViewport: LayoutViewport;
  splitPaneId: GridSplitPaneId;
  viewportRect: LayoutRect;
}

function pushPane(panes: CellRenderPane[], options: PaneOptions): void {
  if (options.viewportRect.width <= 0 || options.viewportRect.height <= 0) return;
  if (options.sheetViewport.width <= 0 || options.sheetViewport.height <= 0) return;

  const window = resolveGridWindow(options);
  if (!window) return;

  panes.push({
    id: options.id,
    frozenColumns: options.frozenColumns,
    frozenRows: options.frozenRows,
    sheetViewport: options.sheetViewport,
    splitPaneId: options.splitPaneId,
    viewportRect: options.viewportRect,
    window,
  });
}

function resolveGridWindow({
  colWindow,
  layout,
  overscan,
  rowWindow,
  sheetViewport,
}: PaneOptions): GridWindow | null {
  const visibleWindow = getVisibleGridWindow(layout, sheetViewport, overscan);
  const rows = rowWindow ?? (visibleWindow
    ? { start: visibleWindow.rowStart, end: visibleWindow.rowEnd }
    : null);
  const cols = colWindow ?? (visibleWindow
    ? { start: visibleWindow.colStart, end: visibleWindow.colEnd }
    : null);

  if (!rows || !cols) return null;

  return {
    colEnd: cols.end,
    colStart: cols.start,
    rowEnd: rows.end,
    rowStart: rows.start,
  };
}

function getColumnHeaderPanes({
  bodyWidth,
  chrome,
  freeze,
  layout,
  overscan,
  viewport,
}: {
  bodyWidth: number;
  chrome: RenderSurfaceChrome;
  freeze: FreezePaneMetrics;
  layout: GridLayoutMetrics;
  overscan: LayoutOverscan;
  viewport: RenderViewport;
}): AxisHeaderRenderPane[] {
  const panes: AxisHeaderRenderPane[] = [];

  pushAxisPane(panes, {
    axis: "column",
    boundaries: layout.columnBoundaries,
    frozen: false,
    overscan: overscan.x,
    sheetOffset: viewport.scrollLeft + freeze.width,
    size: bodyWidth,
    viewportRect: {
      left: chrome.rowHeaderWidth + freeze.width,
      top: 0,
      width: bodyWidth,
      height: chrome.columnHeaderHeight,
    },
  });

  pushAxisPane(panes, {
    axis: "column",
    boundaries: layout.columnBoundaries,
    frozen: true,
    fixedWindow: frozenAxisWindow(freeze.frozenColumns),
    overscan: overscan.x,
    sheetOffset: 0,
    size: freeze.width,
    viewportRect: {
      left: chrome.rowHeaderWidth,
      top: 0,
      width: freeze.width,
      height: chrome.columnHeaderHeight,
    },
  });

  return panes;
}

function getRowHeaderPanes({
  bodyHeight,
  chrome,
  freeze,
  layout,
  overscan,
  viewport,
}: {
  bodyHeight: number;
  chrome: RenderSurfaceChrome;
  freeze: FreezePaneMetrics;
  layout: GridLayoutMetrics;
  overscan: LayoutOverscan;
  viewport: RenderViewport;
}): AxisHeaderRenderPane[] {
  const panes: AxisHeaderRenderPane[] = [];

  pushAxisPane(panes, {
    axis: "row",
    boundaries: layout.rowBoundaries,
    frozen: false,
    overscan: overscan.y,
    sheetOffset: viewport.scrollTop + freeze.height,
    size: bodyHeight,
    viewportRect: {
      left: 0,
      top: chrome.columnHeaderHeight + freeze.height,
      width: chrome.rowHeaderWidth,
      height: bodyHeight,
    },
  });

  pushAxisPane(panes, {
    axis: "row",
    boundaries: layout.rowBoundaries,
    fixedWindow: frozenAxisWindow(freeze.frozenRows),
    frozen: true,
    overscan: overscan.y,
    sheetOffset: 0,
    size: freeze.height,
    viewportRect: {
      left: 0,
      top: chrome.columnHeaderHeight,
      width: chrome.rowHeaderWidth,
      height: freeze.height,
    },
  });

  return panes;
}

function getSplitColumnHeaderPanes({
  chrome,
  layout,
  overscan,
  splitPane,
}: {
  chrome: RenderSurfaceChrome;
  layout: GridLayoutMetrics;
  overscan: LayoutOverscan;
  splitPane: GridSplitPaneViewModel;
}): AxisHeaderRenderPane[] {
  const panes: AxisHeaderRenderPane[] = [];
  const seenLeft = new Set<number>();
  for (const pane of splitPane.panes) {
    if (seenLeft.has(pane.rect.left)) continue;
    seenLeft.add(pane.rect.left);
    pushAxisPane(panes, {
      axis: "column",
      boundaries: layout.columnBoundaries,
      frozen: false,
      overscan: overscan.x,
      sheetOffset: clampPaneScroll(pane.scroll.scrollLeft, layout.width, pane.rect.width),
      size: pane.rect.width,
      viewportRect: {
        height: chrome.columnHeaderHeight,
        left: pane.rect.left,
        top: 0,
        width: pane.rect.width,
      },
    });
  }
  return panes;
}

function getSplitRowHeaderPanes({
  chrome,
  layout,
  overscan,
  splitPane,
}: {
  chrome: RenderSurfaceChrome;
  layout: GridLayoutMetrics;
  overscan: LayoutOverscan;
  splitPane: GridSplitPaneViewModel;
}): AxisHeaderRenderPane[] {
  const panes: AxisHeaderRenderPane[] = [];
  const seenTop = new Set<number>();
  for (const pane of splitPane.panes) {
    if (seenTop.has(pane.rect.top)) continue;
    seenTop.add(pane.rect.top);
    pushAxisPane(panes, {
      axis: "row",
      boundaries: layout.rowBoundaries,
      frozen: false,
      overscan: overscan.y,
      sheetOffset: clampPaneScroll(pane.scroll.scrollTop, layout.height, pane.rect.height),
      size: pane.rect.height,
      viewportRect: {
        height: pane.rect.height,
        left: 0,
        top: pane.rect.top,
        width: chrome.rowHeaderWidth,
      },
    });
  }
  return panes;
}

interface AxisPaneOptions {
  axis: "column" | "row";
  boundaries: number[];
  fixedWindow?: AxisWindow | null;
  frozen: boolean;
  overscan: number;
  sheetOffset: number;
  size: number;
  viewportRect: LayoutRect;
}

function pushAxisPane(panes: AxisHeaderRenderPane[], options: AxisPaneOptions): void {
  if (options.viewportRect.width <= 0 || options.viewportRect.height <= 0 || options.size <= 0) return;

  const window = options.fixedWindow ?? getVisibleAxisWindow(
    options.boundaries,
    options.sheetOffset,
    options.size,
    options.overscan,
  );
  if (!window) return;

  panes.push({
    axis: options.axis,
    frozen: options.frozen,
    sheetOffset: options.sheetOffset,
    viewportRect: options.viewportRect,
    window: {
      end: window.end,
      start: window.start,
    },
  });
}

function getSheetSurfaceRect(
  viewport: RenderViewport,
  chrome: RenderSurfaceChrome,
): LayoutRect {
  return {
    left: chrome.rowHeaderWidth,
    top: chrome.columnHeaderHeight,
    width: Math.max(0, viewport.width - chrome.rowHeaderWidth),
    height: Math.max(0, viewport.height - chrome.columnHeaderHeight),
  };
}

function frozenAxisWindow(count: number): AxisWindow | null {
  if (count <= 0) return null;
  return { start: 0, end: count - 1 };
}

function normalizeFreezePaneCount(count: number, boundaryCount: number): number {
  if (!Number.isFinite(count)) return 0;
  return Math.max(0, Math.min(Math.floor(count), Math.max(0, boundaryCount - 1)));
}

function clampPaneScroll(value: number, contentSize: number, viewportSize: number): number {
  if (!Number.isFinite(value)) return 0;
  return Math.max(0, Math.min(value, Math.max(0, contentSize - viewportSize)));
}

function isRectInFrozenAxis(start: number, size: number, frozenSize: number): boolean {
  if (frozenSize <= 0) return false;
  return start + (size / 2) < frozenSize;
}
