import { getCanvasOverflowHiddenGridBoundaries } from "./sheet-canvas-cell-paint";
import type { GridLayoutMetrics, GridWindow, LayoutRect } from "@msheet/grid-layout";
import {
  prepareGridCanvasContext,
  type GridCanvasContext2D,
  type GridCanvasSurface,
} from "./canvas";
import type { GridFrameModel } from "./grid-frame-model";
import {
  HEADER_THIN_STROKE_WIDTH,
  paintColumnHeaderCanvasContext,
  paintCornerHeaderCanvasContext,
  paintRowHeaderCanvasContext,
  type HeaderSelectionState,
} from "./header-canvas";
import { paintGridRootScrollbarCanvasContext } from "./grid-root-scrollbar-canvas";
import type { GridRootScrollbarModel } from "./grid-root-scrollbar-model";
import {
  paintOverlayCanvasContext,
  type OverlayCanvasCommand,
} from "./overlay-canvas";
import {
  createFreezePaneDividerCommands,
  getOverlayPaneLocalRect,
  type OverlayPanePlacement,
  type PlacedOverlayCanvasCommand,
} from "./overlay-commands";
import {
  createSheetCanvasPaintCaches,
  paintSheetCanvasBackgroundContext,
  paintSheetCanvasCellBackgroundsContext,
  paintSheetCanvasForegroundContext,
  paintSheetCanvasSelectionContext,
  paintSheetCanvasTableBordersContext,
  type SheetCanvasPaintCaches,
} from "./sheet-canvas";
import type {
  CanvasCell,
  CanvasTableRegion,
} from "./sheet-canvas-types";
import type {
  AxisHeaderRenderPane,
  CellRenderPane,
  GridRenderTransaction,
  RenderSurfaceChrome,
} from "./transaction";
import { paintGridPageLayoutCanvasContext } from "./page-layout-canvas";
import type { GridPageLayoutViewModel } from "./page-layout-view-model";

export interface GridViewportCellPanePaintModel {
  cells: readonly CanvasCell[];
  pane: CellRenderPane;
}

export interface GridViewportCanvasElementModel {
  className: string;
  style: GridViewportCanvasElementStyle;
  testId: string;
}

export interface GridViewportCanvasElementStyle {
  height: string;
  left: string;
  pointerEvents: "auto" | "none";
  position: "absolute";
  top: string;
  transform: "translateZ(0)";
  willChange: "transform";
  width: string;
}

export interface GridViewportCanvasElementModelInput {
  pointerEvents?: "auto" | "none";
  testId?: string;
  viewport: GridFrameModel["renderTransaction"]["viewport"];
}

export interface GridViewportCanvasHostModel {
  canvas: GridViewportCanvasElementModel;
  overlayCanvas: GridViewportCanvasElementModel;
  root: GridViewportCanvasHostRootModel;
}

export interface GridViewportCanvasHostModelInput {
  viewport: GridFrameModel["renderTransaction"]["viewport"];
}

export interface GridViewportCanvasHostRootModel {
  ariaHidden: boolean;
  className: string;
  style: GridViewportCanvasHostRootStyle;
}

export interface GridViewportCanvasHostRootStyle {
  height: string;
  left: string;
  position: "sticky";
  top: string;
  width: string;
  zIndex: number;
}

export interface GridViewportCanvasModel {
  foregroundCacheKey?: unknown;
  frameModel: GridFrameModel;
  host: GridViewportCanvasHostModel;
  paintCacheKey?: unknown;
  scrollbarModel?: GridRootScrollbarModel;
  viewport: GridFrameModel["renderTransaction"]["viewport"];
}

export interface GridViewportCanvasModelInput {
  foregroundCacheKey?: unknown;
  frameModel: GridFrameModel;
  paintCacheKey?: unknown;
  scrollbarModel?: GridRootScrollbarModel;
}

export interface GridViewportCanvasPaintInput {
  canvas: GridCanvasSurface;
  cellPanes: readonly GridViewportCellPanePaintModel[];
  foregroundCanvas?: GridCanvasSurface;
  headerSelection: HeaderSelectionState;
  layout: GridLayoutMetrics;
  overlayCommandGroups: readonly (readonly PlacedOverlayCanvasCommand[])[];
  pageLayout: GridPageLayoutViewModel;
  paintCaches: SheetCanvasPaintCaches;
  pixelRatio?: number;
  renderTransaction: GridRenderTransaction;
  scrollbarModel?: GridRootScrollbarModel;
  showGridlines: boolean;
  tableRegions: readonly CanvasTableRegion[];
  visibleWindow: GridWindow;
}

export interface GridViewportCanvasContextPaintInput
  extends Omit<GridViewportCanvasPaintInput, "canvas" | "pixelRatio"> {
  ctx: GridCanvasContext2D;
  pixelRatio?: number;
}

export interface GridViewportCanvasModelPaintInput {
  canvas: GridCanvasSurface;
  foregroundCanvas?: GridCanvasSurface;
  model: GridViewportCanvasModel;
  paintCaches: SheetCanvasPaintCaches;
  pixelRatio?: number;
}

export type GridViewportCanvasPixelRatioProvider = () => number;

export interface GridViewportCanvasSurfaceController {
  paint(input: GridViewportCanvasSurfacePaintInput): void;
}

export interface GridViewportCanvasSurfaceControllerInput {
  canvas: GridCanvasSurface;
  createCacheCanvas?: () => GridCanvasSurface;
  getPixelRatio?: GridViewportCanvasPixelRatioProvider;
  overlayCanvas?: GridCanvasSurface;
}

export interface GridViewportCanvasSurfacePaintInput {
  model: GridViewportCanvasModel;
  paintCacheKey?: unknown;
}

export interface GridViewportFramePaintInput {
  canvas: GridCanvasSurface;
  foregroundCanvas?: GridCanvasSurface;
  frameModel: GridFrameModel;
  paintCaches: SheetCanvasPaintCaches;
  pixelRatio?: number;
  scrollbarModel?: GridRootScrollbarModel;
}

export interface GridViewportFrameContextPaintInput
  extends Omit<GridViewportFramePaintInput, "canvas" | "pixelRatio"> {
  ctx: GridCanvasContext2D;
  pixelRatio?: number;
}

interface OverlayPaneConfig {
  scrollLeft: number;
  scrollTop: number;
  stickyLeftOffset?: number;
  stickyTopOffset?: number;
  stickyX: boolean;
  stickyY: boolean;
  viewportRect: LayoutRect;
}

interface GridViewportForegroundCacheSnapshot {
  cellPanes: readonly GridViewportCellPanePaintModel[];
  foregroundCacheKey: unknown;
  layout: GridLayoutMetrics;
  paintCacheKey: unknown;
  pixelRatio: number;
  renderTransaction: GridRenderTransaction;
  showGridlines: boolean;
  visibleWindow: GridWindow;
}

interface GridViewportForegroundCanvasPaintInput {
  canvas: GridCanvasSurface;
  cellPanes: readonly GridViewportCellPanePaintModel[];
  layout: GridLayoutMetrics;
  paintCaches: SheetCanvasPaintCaches;
  pixelRatio: number;
  renderTransaction: GridRenderTransaction;
  showGridlines: boolean;
}

const GRID_VIEWPORT_CANVAS_ROOT_CLASS_NAME = "sticky left-0 top-0 z-[1] h-0 w-0";
const GRID_VIEWPORT_CANVAS_CLASS_NAME = "absolute left-0 top-0";
const GRID_VIEWPORT_CANVAS_TEST_ID = "grid-viewport-canvas";
const GRID_VIEWPORT_OVERLAY_CANVAS_TEST_ID = "grid-viewport-overlay-canvas";
const EMPTY_HEADER_SELECTION: HeaderSelectionState = { ranges: [] };
const SELECTION_OVERLAY_COMMAND_GROUP_INDEX = 3;

export function createGridViewportCanvasModel({
  foregroundCacheKey,
  frameModel,
  paintCacheKey,
  scrollbarModel,
}: GridViewportCanvasModelInput): GridViewportCanvasModel {
  const viewport = frameModel.renderTransaction.viewport;

  return {
    ...(foregroundCacheKey !== undefined ? { foregroundCacheKey } : {}),
    frameModel,
    host: createGridViewportCanvasHostModel({ viewport }),
    ...(paintCacheKey !== undefined ? { paintCacheKey } : {}),
    ...(scrollbarModel ? { scrollbarModel } : {}),
    viewport,
  };
}

export function createGridViewportCanvasHostModel({
  viewport,
}: GridViewportCanvasHostModelInput): GridViewportCanvasHostModel {
  return {
    canvas: createGridViewportCanvasElementModel({ viewport }),
    overlayCanvas: createGridViewportCanvasElementModel({
      pointerEvents: "none",
      testId: GRID_VIEWPORT_OVERLAY_CANVAS_TEST_ID,
      viewport,
    }),
    root: {
      ariaHidden: true,
      className: GRID_VIEWPORT_CANVAS_ROOT_CLASS_NAME,
      style: {
        height: "0",
        left: "0",
        position: "sticky",
        top: "0",
        width: "0",
        zIndex: 1,
      },
    },
  };
}

export function createGridViewportCanvasElementModel({
  pointerEvents = "auto",
  testId = GRID_VIEWPORT_CANVAS_TEST_ID,
  viewport,
}: GridViewportCanvasElementModelInput): GridViewportCanvasElementModel {
  return {
    className: `${GRID_VIEWPORT_CANVAS_CLASS_NAME} pointer-events-${pointerEvents}`,
    style: {
      height: `${viewport.height}px`,
      left: "0",
      pointerEvents,
      position: "absolute",
      top: "0",
      transform: "translateZ(0)",
      willChange: "transform",
      width: `${viewport.width}px`,
    },
    testId,
  };
}

export function createGridViewportCanvasSurfaceController({
  canvas,
  createCacheCanvas,
  getPixelRatio = getDefaultGridViewportCanvasPixelRatio,
  overlayCanvas,
}: GridViewportCanvasSurfaceControllerInput): GridViewportCanvasSurfaceController {
  let hasPaintCacheKey = false;
  let paintCacheKey: unknown;
  let paintCaches = createSheetCanvasPaintCaches();
  let foregroundCanvas = overlayCanvas ? null : createCacheCanvas?.() ?? null;
  let foregroundStagingCanvas = overlayCanvas ? null : createCacheCanvas?.() ?? null;
  let foregroundCacheSnapshot: GridViewportForegroundCacheSnapshot | null = null;
  let overlayCacheSnapshot: GridViewportCanvasModel | null = null;

  return {
    paint({
      model,
      paintCacheKey: nextPaintCacheKey,
    }: GridViewportCanvasSurfacePaintInput) {
      if (!hasPaintCacheKey) {
        hasPaintCacheKey = true;
        paintCacheKey = nextPaintCacheKey;
      } else if (!Object.is(paintCacheKey, nextPaintCacheKey)) {
        paintCacheKey = nextPaintCacheKey;
        paintCaches = createSheetCanvasPaintCaches();
        foregroundCacheSnapshot = null;
      }

      const pixelRatio = getPixelRatio();
      if (overlayCanvas) {
        const foregroundReusable = isGridViewportForegroundCacheReusable(
          foregroundCacheSnapshot,
          model,
          nextPaintCacheKey,
          pixelRatio,
        );
        if (!foregroundReusable) {
          if (isGridViewportForegroundCacheScrollCompatible(
            foregroundCacheSnapshot,
            model,
            nextPaintCacheKey,
            pixelRatio,
          )) {
            paintGridViewportForegroundCanvasIncremental({
              canvas,
              cellPanes: model.frameModel.cellPanes,
              layout: model.frameModel.layout,
              paintCaches,
              pixelRatio,
              preserveCanvas: true,
              previousCanvas: canvas,
              previousCellPanes: foregroundCacheSnapshot!.cellPanes,
              previousTransaction: foregroundCacheSnapshot!.renderTransaction,
              renderTransaction: model.frameModel.renderTransaction,
              showGridlines: model.frameModel.showGridlines,
            });
          } else {
            paintGridViewportForegroundCanvas({
              canvas,
              cellPanes: model.frameModel.cellPanes,
              layout: model.frameModel.layout,
              paintCaches,
              pixelRatio,
              renderTransaction: model.frameModel.renderTransaction,
              showGridlines: model.frameModel.showGridlines,
            });
          }
          foregroundCacheSnapshot = createGridViewportForegroundCacheSnapshot(
            model,
            nextPaintCacheKey,
            pixelRatio,
          );
        }
        if (
          !foregroundReusable
          || !overlayCacheSnapshot
          || !areGridViewportStaticOverlaysEqual(overlayCacheSnapshot, model)
        ) {
          paintGridViewportOverlayCanvasModel({
            canvas: overlayCanvas,
            model,
            pixelRatio,
          });
        }
        overlayCacheSnapshot = model;
        return;
      }

      const canCompositeForeground = Boolean(
        foregroundCanvas
        && canvas.getContext("2d")?.drawImage,
      );
      if (
        canCompositeForeground
        && foregroundCanvas
        && !isGridViewportForegroundCacheReusable(
          foregroundCacheSnapshot,
          model,
          nextPaintCacheKey,
          pixelRatio,
        )
      ) {
        if (
          foregroundStagingCanvas
          && isGridViewportForegroundCacheScrollCompatible(
            foregroundCacheSnapshot,
            model,
            nextPaintCacheKey,
            pixelRatio,
          )
        ) {
          paintGridViewportForegroundCanvasIncremental({
            canvas: foregroundStagingCanvas,
            cellPanes: model.frameModel.cellPanes,
            layout: model.frameModel.layout,
            paintCaches,
            pixelRatio,
            previousCanvas: foregroundCanvas,
            previousCellPanes: foregroundCacheSnapshot!.cellPanes,
            previousTransaction: foregroundCacheSnapshot!.renderTransaction,
            renderTransaction: model.frameModel.renderTransaction,
            showGridlines: model.frameModel.showGridlines,
          });
          const previousCanvas = foregroundCanvas;
          foregroundCanvas = foregroundStagingCanvas;
          foregroundStagingCanvas = previousCanvas;
        } else {
          paintGridViewportForegroundCanvas({
            canvas: foregroundCanvas,
            cellPanes: model.frameModel.cellPanes,
            layout: model.frameModel.layout,
            paintCaches,
            pixelRatio,
            renderTransaction: model.frameModel.renderTransaction,
            showGridlines: model.frameModel.showGridlines,
          });
        }
        foregroundCacheSnapshot = createGridViewportForegroundCacheSnapshot(
          model,
          nextPaintCacheKey,
          pixelRatio,
        );
      }

      paintGridViewportCanvasModel({
        canvas,
        ...(canCompositeForeground && foregroundCanvas
          ? { foregroundCanvas }
          : {}),
        model,
        paintCaches,
        pixelRatio,
      });
    },
  };
}

export function paintGridViewportCanvasModel({
  canvas,
  foregroundCanvas,
  model,
  paintCaches,
  pixelRatio = 1,
}: GridViewportCanvasModelPaintInput) {
  paintGridViewportFrame({
    canvas,
    foregroundCanvas,
    frameModel: model.frameModel,
    paintCaches,
    pixelRatio,
    scrollbarModel: model.scrollbarModel,
  });
}

function getDefaultGridViewportCanvasPixelRatio(): number {
  return 1;
}

function createGridViewportForegroundCacheSnapshot(
  model: GridViewportCanvasModel,
  paintCacheKey: unknown,
  pixelRatio: number,
): GridViewportForegroundCacheSnapshot {
  return {
    cellPanes: model.frameModel.cellPanes,
    foregroundCacheKey: model.foregroundCacheKey,
    layout: model.frameModel.layout,
    paintCacheKey,
    pixelRatio,
    renderTransaction: model.frameModel.renderTransaction,
    showGridlines: model.frameModel.showGridlines,
    visibleWindow: model.frameModel.visibleWindow,
  };
}

function isGridViewportForegroundCacheReusable(
  snapshot: GridViewportForegroundCacheSnapshot | null,
  model: GridViewportCanvasModel,
  paintCacheKey: unknown,
  pixelRatio: number,
): boolean {
  if (!snapshot || model.foregroundCacheKey === undefined) return false;
  return (
    isGridViewportForegroundCacheContentCompatible(
      snapshot,
      model,
      paintCacheKey,
      pixelRatio,
    )
    && areGridViewportsEqual(
      snapshot.renderTransaction.viewport,
      model.frameModel.renderTransaction.viewport,
    )
    && areGridWindowsEqual(snapshot.visibleWindow, model.frameModel.visibleWindow)
    && areGridViewportCellBackgroundsEqual(
      snapshot.cellPanes,
      model.frameModel.cellPanes,
    )
  );
}

function areGridViewportCellBackgroundsEqual(
  previousPanes: readonly GridViewportCellPanePaintModel[],
  nextPanes: readonly GridViewportCellPanePaintModel[],
): boolean {
  if (previousPanes.length !== nextPanes.length) return false;
  return nextPanes.every((nextPane) => {
    const previousPane = previousPanes.find((candidate) =>
      candidate.pane.id === nextPane.pane.id
    );
    if (!previousPane || previousPane.cells.length !== nextPane.cells.length) {
      return false;
    }
    return nextPane.cells.every((cell, index) => {
      const previousCell = previousPane.cells[index];
      return previousCell !== undefined
        && getCanvasCellBoundsKey(previousCell) === getCanvasCellBoundsKey(cell)
        && previousCell.backgroundColor === cell.backgroundColor
        && previousCell.backgroundPaintLayer === cell.backgroundPaintLayer;
    });
  });
}

function isGridViewportForegroundCacheContentCompatible(
  snapshot: GridViewportForegroundCacheSnapshot | null,
  model: GridViewportCanvasModel,
  paintCacheKey: unknown,
  pixelRatio: number,
): snapshot is GridViewportForegroundCacheSnapshot {
  return Boolean(
    snapshot
    && model.foregroundCacheKey !== undefined
    && Object.is(snapshot.foregroundCacheKey, model.foregroundCacheKey)
    && snapshot.layout === model.frameModel.layout
    && Object.is(snapshot.paintCacheKey, paintCacheKey)
    && snapshot.pixelRatio === pixelRatio
    && snapshot.showGridlines === model.frameModel.showGridlines
  );
}

function isGridViewportForegroundCacheScrollCompatible(
  snapshot: GridViewportForegroundCacheSnapshot | null,
  model: GridViewportCanvasModel,
  paintCacheKey: unknown,
  pixelRatio: number,
): snapshot is GridViewportForegroundCacheSnapshot {
  if (!isGridViewportForegroundCacheContentCompatible(
    snapshot,
    model,
    paintCacheKey,
    pixelRatio,
  )) {
    return false;
  }

  // A run can keep painting beyond its owner/window. When its owner enters or
  // leaves the projected set, discard cached foreground (including suppression)
  // instead of retaining pixels that the next full frame would not paint.
  const runOwners = (panes: readonly GridViewportCellPanePaintModel[]) => panes.flatMap(({pane, cells}) =>
    cells.filter(cell => cell.centerAcrossRun).map(cell => `${pane.id}:${getCanvasCellBoundsKey(cell)}`)).sort();
  const previousRuns = runOwners(snapshot.cellPanes), nextRuns = runOwners(model.frameModel.cellPanes);
  if (previousRuns.length !== nextRuns.length || previousRuns.some((key, index) => key !== nextRuns[index])) return false;

  const previous = snapshot.renderTransaction;
  const next = model.frameModel.renderTransaction;
  if (
    previous.viewport.width !== next.viewport.width
    || previous.viewport.height !== next.viewport.height
    || previous.cellPanes.length !== next.cellPanes.length
  ) {
    return false;
  }

  return next.cellPanes.every((nextPane) => {
    const previousPane = findMatchingCellRenderPane(previous, nextPane);
    if (!previousPane || !areLayoutRectsEqual(
      previousPane.viewportRect,
      nextPane.viewportRect,
    )) {
      return false;
    }
    const deltaX = previousPane.sheetViewport.left - nextPane.sheetViewport.left;
    const deltaY = previousPane.sheetViewport.top - nextPane.sheetViewport.top;
    return (
      Math.abs(deltaX) < nextPane.viewportRect.width
      && Math.abs(deltaY) < nextPane.viewportRect.height
      && isDevicePixelAligned(deltaX, pixelRatio)
      && isDevicePixelAligned(deltaY, pixelRatio)
    );
  });
}

function isDevicePixelAligned(value: number, pixelRatio: number): boolean {
  const devicePixels = value * pixelRatio;
  return Math.abs(devicePixels - Math.round(devicePixels)) < 1e-6;
}

function areGridViewportsEqual(
  left: GridRenderTransaction["viewport"],
  right: GridRenderTransaction["viewport"],
): boolean {
  return left.height === right.height
    && left.scrollLeft === right.scrollLeft
    && left.scrollTop === right.scrollTop
    && left.width === right.width;
}

function areGridWindowsEqual(left: GridWindow, right: GridWindow): boolean {
  return left.colEnd === right.colEnd
    && left.colStart === right.colStart
    && left.rowEnd === right.rowEnd
    && left.rowStart === right.rowStart;
}

function areLayoutRectsEqual(left: LayoutRect, right: LayoutRect): boolean {
  return left.height === right.height
    && left.left === right.left
    && left.top === right.top
    && left.width === right.width;
}

function findMatchingCellRenderPane(
  transaction: GridRenderTransaction,
  target: CellRenderPane,
): CellRenderPane | undefined {
  return transaction.cellPanes.find((pane) =>
    pane.id === target.id
  );
}

function paintGridViewportForegroundCanvas({
  canvas,
  cellPanes,
  layout,
  paintCaches,
  pixelRatio,
  renderTransaction,
  showGridlines,
}: GridViewportForegroundCanvasPaintInput): void {
  const ctx = prepareGridCanvasContext({
    canvas,
    height: renderTransaction.viewport.height,
    pixelRatio,
    width: renderTransaction.viewport.width,
  });
  if (!ctx) return;

  for (const { cells, pane } of cellPanes) {
    paintInRect(ctx, pane.viewportRect, () => {
      paintSheetCanvasBackgroundContext(
        ctx,
        layout,
        cells,
        {
          height: pane.viewportRect.height,
          scrollLeft: pane.sheetViewport.left,
          scrollTop: pane.sheetViewport.top,
          width: pane.viewportRect.width,
        },
        paintCaches,
        pixelRatio,
        showGridlines,
      );
      paintSheetCanvasForegroundContext(
        ctx,
        cells,
        {
          height: pane.viewportRect.height,
          scrollLeft: pane.sheetViewport.left,
          scrollTop: pane.sheetViewport.top,
          width: pane.viewportRect.width,
        },
        paintCaches,
      );
    });
  }
}

function paintGridViewportForegroundCanvasIncremental({
  canvas,
  cellPanes,
  layout,
  paintCaches,
  pixelRatio,
  preserveCanvas = false,
  previousCanvas,
  previousCellPanes,
  previousTransaction,
  renderTransaction,
  showGridlines,
}: GridViewportForegroundCanvasPaintInput & {
  previousCanvas: GridCanvasSurface;
  previousCellPanes: readonly GridViewportCellPanePaintModel[];
  previousTransaction: GridRenderTransaction;
  preserveCanvas?: boolean;
}): void {
  const ctx = preserveCanvas
    ? canvas.getContext("2d")
    : prepareGridCanvasContext({
        canvas,
        height: renderTransaction.viewport.height,
        pixelRatio,
        width: renderTransaction.viewport.width,
      });
  if (ctx && preserveCanvas) {
    ctx.setTransform(pixelRatio, 0, 0, pixelRatio, 0, 0);
  }
  if (!ctx?.drawImage) {
    paintGridViewportForegroundCanvas({
      canvas,
      cellPanes,
      layout,
      paintCaches,
      pixelRatio,
      renderTransaction,
      showGridlines,
    });
    return;
  }

  for (const { cells, pane } of cellPanes) {
    const previousPane = findMatchingCellRenderPane(previousTransaction, pane);
    if (!previousPane) continue;
    const previousPaneModel = previousCellPanes.find((candidate) =>
      candidate.pane.id === pane.id
    );
    const deltaX = previousPane.sheetViewport.left - pane.sheetViewport.left;
    const deltaY = previousPane.sheetViewport.top - pane.sheetViewport.top;

    if (deltaX !== 0 || deltaY !== 0 || previousCanvas !== canvas) {
      ctx.save();
      ctx.beginPath();
      ctx.rect(
        pane.viewportRect.left,
        pane.viewportRect.top,
        pane.viewportRect.width,
        pane.viewportRect.height,
      );
      ctx.clip();
      ctx.drawImage(
        previousCanvas,
        deltaX,
        deltaY,
        renderTransaction.viewport.width,
        renderTransaction.viewport.height,
      );
      ctx.restore();
    }

    const exposedRects = getGridViewportExposedRects(
      pane.viewportRect,
      deltaX,
      deltaY,
    );
    const previousCellsByBounds = new Map(
      (previousPaneModel?.cells ?? []).map((cell) => [
        getCanvasCellBoundsKey(cell),
        cell,
      ]),
    );
    const backgroundCellsToPaint = cells.filter((cell) => {
      const previousCell = previousCellsByBounds.get(getCanvasCellBoundsKey(cell));
      return (
        !previousCell
        || previousCell.backgroundColor !== cell.backgroundColor
        || previousCell.backgroundPaintLayer !== cell.backgroundPaintLayer
        || exposedRects.some((rect) => doLayoutRectsIntersect(
          rect,
          getCanvasCellForegroundViewportRect(cell, pane),
        ))
      );
    });
    if (backgroundCellsToPaint.length === 0) continue;
    // Clearing a neighbour's fill also erases overflow from other row cells.
    // Repaint their foreground without clearing their backgrounds in turn.
    const backgroundCells = new Set(backgroundCellsToPaint);
    const dirtyRects = backgroundCellsToPaint.map(cell => ({
      left: cell.rect.left - pane.sheetViewport.left + pane.viewportRect.left,
      top: cell.rect.top - pane.sheetViewport.top + pane.viewportRect.top,
      width: cell.rect.width, height: cell.rect.height,
    }));
    const foregroundCellsToPaint = cells.filter(cell => {
      if (backgroundCells.has(cell)) return true;
      if (cell.displayValue === "" && !cell.fill || cell.wrapStyle !== "overflow" && !cell.centerAcrossRun) return false;
      const foregroundRect = getCanvasCellForegroundViewportRect(cell, pane);
      return dirtyRects.some(rect => doLayoutRectsIntersect(foregroundRect, rect));
    });

    ctx.save();
    ctx.beginPath();
    ctx.rect(
      pane.viewportRect.left,
      pane.viewportRect.top,
      pane.viewportRect.width,
      pane.viewportRect.height,
    );
    ctx.clip();
    ctx.translate(pane.viewportRect.left, pane.viewportRect.top);
    paintSheetCanvasCellBackgroundsContext(
      ctx,
      layout,
      backgroundCellsToPaint,
      {
        height: pane.viewportRect.height,
        scrollLeft: pane.sheetViewport.left,
        scrollTop: pane.sheetViewport.top,
        width: pane.viewportRect.width,
      },
      paintCaches,
      pixelRatio,
      showGridlines,
      showGridlines ? getCanvasOverflowHiddenGridBoundaries(ctx, paintCaches, layout, cells) : new Map(),
    );
    // Foreground outside the cleared cells is still on the cached canvas.
    // Repainting it would darken antialiased text, so clip to the dirty union.
    ctx.beginPath();
    for (const rect of dirtyRects) {
      ctx.rect(
        rect.left - pane.viewportRect.left,
        rect.top - pane.viewportRect.top,
        rect.width,
        rect.height,
      );
    }
    ctx.clip();
    paintSheetCanvasForegroundContext(
      ctx,
      foregroundCellsToPaint,
      {
        height: pane.viewportRect.height,
        scrollLeft: pane.sheetViewport.left,
        scrollTop: pane.sheetViewport.top,
        width: pane.viewportRect.width,
      },
      paintCaches,
    );
    ctx.restore();
  }
}

function getGridViewportExposedRects(
  paneRect: LayoutRect,
  deltaX: number,
  deltaY: number,
): LayoutRect[] {
  const rects: LayoutRect[] = [];
  if (deltaX !== 0) {
    const width = Math.min(paneRect.width, Math.abs(deltaX));
    rects.push({
      height: paneRect.height,
      left: deltaX < 0
        ? paneRect.left + paneRect.width - width
        : paneRect.left,
      top: paneRect.top,
      width,
    });
  }
  if (deltaY !== 0) {
    const height = Math.min(paneRect.height, Math.abs(deltaY));
    rects.push({
      height,
      left: paneRect.left,
      top: deltaY < 0
        ? paneRect.top + paneRect.height - height
        : paneRect.top,
      width: paneRect.width,
    });
  }
  return rects;
}

function getCanvasCellForegroundViewportRect(
  cell: CanvasCell,
  pane: CellRenderPane,
): LayoutRect {
  const contentLeft = Math.min(cell.rect.left, cell.textClipRect.left);
  const contentRight = Math.max(
    cell.rect.left + cell.rect.width,
    cell.textClipRect.left + cell.textClipRect.width,
  );
  return {
    height: cell.rect.height,
    left: pane.viewportRect.left + contentLeft - pane.sheetViewport.left,
    top: pane.viewportRect.top + cell.rect.top - pane.sheetViewport.top,
    width: contentRight - contentLeft,
  };
}

function doLayoutRectsIntersect(left: LayoutRect, right: LayoutRect): boolean {
  return left.left < right.left + right.width
    && left.left + left.width > right.left
    && left.top < right.top + right.height
    && left.top + left.height > right.top;
}

function getCanvasCellBoundsKey(cell: CanvasCell): string {
  return [
    cell.bounds.topLeft.row,
    cell.bounds.topLeft.col,
    cell.bounds.bottomRight.row,
    cell.bounds.bottomRight.col,
  ].join(":");
}

export function paintGridViewportFrame({
  canvas,
  foregroundCanvas,
  frameModel,
  paintCaches,
  pixelRatio = 1,
  scrollbarModel,
}: GridViewportFramePaintInput) {
  paintGridViewportCanvas({
    canvas,
    foregroundCanvas,
    ...frameModel,
    paintCaches,
    pixelRatio,
    scrollbarModel,
  });
}

export function paintGridViewportFrameContext({
  ctx,
  frameModel,
  paintCaches,
  pixelRatio = 1,
}: GridViewportFrameContextPaintInput) {
  paintGridViewportCanvasContext({
    ctx,
    ...frameModel,
    paintCaches,
    pixelRatio,
  });
}

export function paintGridViewportCanvas({
  canvas,
  cellPanes,
  foregroundCanvas,
  headerSelection,
  layout,
  overlayCommandGroups,
  pageLayout,
  paintCaches,
  pixelRatio = 1,
  renderTransaction,
  scrollbarModel,
  showGridlines,
  tableRegions,
  visibleWindow,
}: GridViewportCanvasPaintInput) {
  const ctx = prepareGridCanvasContext({
    canvas,
    height: renderTransaction.viewport.height,
    pixelRatio,
    width: renderTransaction.viewport.width,
  });
  if (!ctx) return;

  paintGridViewportCanvasContext({
    cellPanes,
    ctx,
    foregroundCanvas,
    headerSelection,
    layout,
    overlayCommandGroups,
    pageLayout,
    paintCaches,
    pixelRatio,
    renderTransaction,
    scrollbarModel,
    showGridlines,
    tableRegions,
    visibleWindow,
  });
}

export function paintGridViewportCanvasContext({
  cellPanes,
  ctx,
  foregroundCanvas,
  headerSelection,
  layout,
  overlayCommandGroups,
  pageLayout,
  paintCaches,
  pixelRatio = 1,
  renderTransaction,
  scrollbarModel,
  showGridlines,
  tableRegions,
  visibleWindow,
}: GridViewportCanvasContextPaintInput) {
  const chrome = getTransactionChrome(renderTransaction);
  const overlayPanes = renderTransaction.cellPanes.map((pane) =>
    getOverlayPane(pane, renderTransaction)
  );
  const freezeDividerCommands = createFreezePaneDividerCommands(renderTransaction);

  ctx.fillStyle = "#ffffff";
  ctx.fillRect(0, 0, renderTransaction.viewport.width, renderTransaction.viewport.height);

  if (!foregroundCanvas || !ctx.drawImage) {
    for (const { cells, pane } of cellPanes) {
      paintInRect(ctx, pane.viewportRect, () => {
        paintSheetCanvasBackgroundContext(
          ctx,
          layout,
          cells,
          {
            height: pane.viewportRect.height,
            scrollLeft: pane.sheetViewport.left,
            scrollTop: pane.sheetViewport.top,
            width: pane.viewportRect.width,
          },
          paintCaches,
          pixelRatio,
          showGridlines,
        );
      });
    }
  }

  if (foregroundCanvas && ctx.drawImage) {
    ctx.drawImage(
      foregroundCanvas,
      0,
      0,
      renderTransaction.viewport.width,
      renderTransaction.viewport.height,
    );
  } else {
    for (const { cells, pane } of cellPanes) {
      paintInRect(ctx, pane.viewportRect, () => {
        paintSheetCanvasForegroundContext(
          ctx,
          cells,
          {
            height: pane.viewportRect.height,
            scrollLeft: pane.sheetViewport.left,
            scrollTop: pane.sheetViewport.top,
            width: pane.viewportRect.width,
          },
          paintCaches,
        );
      });
    }
  }

  paintGridPageLayoutCanvasContext({
    ctx,
    model: pageLayout,
    renderTransaction,
  });

  paintGridViewportSelectionBackgrounds(ctx, cellPanes);

  for (const { pane } of cellPanes) {
    paintInRect(ctx, pane.viewportRect, () => {
      paintSheetCanvasTableBordersContext(
        ctx,
        layout,
        tableRegions,
        {
          height: pane.viewportRect.height,
          scrollLeft: pane.sheetViewport.left,
          scrollTop: pane.sheetViewport.top,
          width: pane.viewportRect.width,
        },
      );
    });
  }

  for (const commands of overlayCommandGroups) {
    paintPlacedOverlayCommands(ctx, overlayPanes, commands);
  }

  paintInRect(ctx, renderTransaction.sheetSurfaceRect, () => {
    paintOverlayCanvasContext(ctx, freezeDividerCommands);
  });

  if (chrome.columnHeaderHeight > 0 || chrome.rowHeaderWidth > 0) {
    paintColumnHeaders(
      ctx,
      layout,
      renderTransaction.columnHeaderPanes,
      headerSelection,
      chrome,
      visibleWindow,
      pixelRatio,
    );
    paintRowHeaders(
      ctx,
      layout,
      renderTransaction.rowHeaderPanes,
      headerSelection,
      chrome,
      visibleWindow,
      pixelRatio,
    );
    paintInRect(ctx, {
      height: chrome.columnHeaderHeight + HEADER_THIN_STROKE_WIDTH,
      left: 0,
      top: 0,
      width: chrome.rowHeaderWidth + HEADER_THIN_STROKE_WIDTH,
    }, () => {
      paintCornerHeaderCanvasContext(
        ctx,
        chrome.columnHeaderHeight + HEADER_THIN_STROKE_WIDTH,
        chrome.rowHeaderWidth + HEADER_THIN_STROKE_WIDTH,
        chrome,
        pixelRatio,
      );
    });
  }
  if (scrollbarModel) {
    paintGridRootScrollbarCanvasContext({
      ctx,
      scrollbarModel,
    });
  }
}

function paintGridViewportOverlayCanvasModel({
  canvas,
  model,
  pixelRatio,
}: {
  canvas: GridCanvasSurface;
  model: GridViewportCanvasModel;
  pixelRatio: number;
}): void {
  const {
    cellPanes,
    layout,
    overlayCommandGroups,
    pageLayout,
    renderTransaction,
    tableRegions,
    visibleWindow,
  } = model.frameModel;
  const ctx = prepareGridCanvasContext({
    canvas,
    height: renderTransaction.viewport.height,
    pixelRatio,
    width: renderTransaction.viewport.width,
  });
  if (!ctx) return;

  const chrome = getTransactionChrome(renderTransaction);
  const overlayPanes = renderTransaction.cellPanes.map((pane) =>
    getOverlayPane(pane, renderTransaction)
  );
  paintGridPageLayoutCanvasContext({
    ctx,
    model: pageLayout,
    renderTransaction,
  });
  for (const { pane } of cellPanes) {
    paintInRect(ctx, pane.viewportRect, () => {
      paintSheetCanvasTableBordersContext(
        ctx,
        layout,
        tableRegions,
        {
          height: pane.viewportRect.height,
          scrollLeft: pane.sheetViewport.left,
          scrollTop: pane.sheetViewport.top,
          width: pane.viewportRect.width,
        },
      );
    });
  }
  for (const [index, commands] of overlayCommandGroups.entries()) {
    if (index === SELECTION_OVERLAY_COMMAND_GROUP_INDEX) continue;
    paintPlacedOverlayCommands(ctx, overlayPanes, commands);
  }
  paintInRect(ctx, renderTransaction.sheetSurfaceRect, () => {
    paintOverlayCanvasContext(
      ctx,
      createFreezePaneDividerCommands(renderTransaction),
    );
  });
  if (chrome.columnHeaderHeight > 0 || chrome.rowHeaderWidth > 0) {
    paintColumnHeaders(
      ctx,
      layout,
      renderTransaction.columnHeaderPanes,
      EMPTY_HEADER_SELECTION,
      chrome,
      visibleWindow,
      pixelRatio,
    );
    paintRowHeaders(
      ctx,
      layout,
      renderTransaction.rowHeaderPanes,
      EMPTY_HEADER_SELECTION,
      chrome,
      visibleWindow,
      pixelRatio,
    );
    paintInRect(ctx, {
      height: chrome.columnHeaderHeight + HEADER_THIN_STROKE_WIDTH,
      left: 0,
      top: 0,
      width: chrome.rowHeaderWidth + HEADER_THIN_STROKE_WIDTH,
    }, () => {
      paintCornerHeaderCanvasContext(
        ctx,
        chrome.columnHeaderHeight + HEADER_THIN_STROKE_WIDTH,
        chrome.rowHeaderWidth + HEADER_THIN_STROKE_WIDTH,
        chrome,
        pixelRatio,
      );
    });
  }
  if (model.scrollbarModel) {
    paintGridRootScrollbarCanvasContext({
      ctx,
      scrollbarModel: model.scrollbarModel,
    });
  }
}

function areGridViewportStaticOverlaysEqual(
  previousModel: GridViewportCanvasModel,
  model: GridViewportCanvasModel,
): boolean {
  const previousGroups = previousModel.frameModel.overlayCommandGroups.filter(
    (_commands, index) => index !== SELECTION_OVERLAY_COMMAND_GROUP_INDEX,
  );
  const groups = model.frameModel.overlayCommandGroups.filter(
    (_commands, index) => index !== SELECTION_OVERLAY_COMMAND_GROUP_INDEX,
  );
  return JSON.stringify(previousGroups) === JSON.stringify(groups)
    && previousModel.frameModel.pageLayout === model.frameModel.pageLayout
    && areCanvasTableRegionsEqual(
      previousModel.frameModel.tableRegions,
      model.frameModel.tableRegions,
    )
    && areGridRootScrollbarModelsEqual(
      previousModel.scrollbarModel,
      model.scrollbarModel,
    );
}

function areCanvasTableRegionsEqual(
  left: readonly CanvasTableRegion[],
  right: readonly CanvasTableRegion[],
): boolean {
  return left.length === right.length && left.every((region, index) => {
    const candidate = right[index];
    return candidate !== undefined
      && region.active === candidate.active
      && region.bounds.topLeft.row === candidate.bounds.topLeft.row
      && region.bounds.topLeft.col === candidate.bounds.topLeft.col
      && region.bounds.bottomRight.row === candidate.bounds.bottomRight.row
      && region.bounds.bottomRight.col === candidate.bounds.bottomRight.col
      && region.id === candidate.id
      && region.showTotals === candidate.showTotals;
  });
}

function areGridRootScrollbarModelsEqual(
  left: GridRootScrollbarModel | undefined,
  right: GridRootScrollbarModel | undefined,
): boolean {
  if (left === right) return true;
  if (!left || !right) return false;
  return areGridRootScrollbarAxesEqual(left.horizontal, right.horizontal)
    && areGridRootScrollbarAxesEqual(left.vertical, right.vertical);
}

function areGridRootScrollbarAxesEqual(
  left: GridRootScrollbarModel["horizontal"],
  right: GridRootScrollbarModel["horizontal"],
): boolean {
  if (left === right) return true;
  if (!left || !right) return false;
  return left.scrollOffset === right.scrollOffset
    && areLayoutRectsEqual(left.thumb, right.thumb);
}

function paintGridViewportSelectionBackgrounds(
  ctx: GridCanvasContext2D,
  cellPanes: readonly GridViewportCellPanePaintModel[],
): void {
  for (const { cells, pane } of cellPanes) {
    paintInRect(ctx, pane.viewportRect, () => {
      paintSheetCanvasSelectionContext(
        ctx,
        cells,
        {
          height: pane.viewportRect.height,
          scrollLeft: pane.sheetViewport.left,
          scrollTop: pane.sheetViewport.top,
          width: pane.viewportRect.width,
        },
      );
    });
  }
}

function paintColumnHeaders(
  ctx: GridCanvasContext2D,
  layout: GridLayoutMetrics,
  panes: readonly AxisHeaderRenderPane[],
  selection: HeaderSelectionState,
  chrome: RenderSurfaceChrome,
  visibleWindow: GridWindow,
  pixelRatio: number,
) {
  for (const pane of panes) {
    const canvasHeight = chrome.columnHeaderHeight + HEADER_THIN_STROKE_WIDTH;
    const canvasWidth = pane.viewportRect.width + HEADER_THIN_STROKE_WIDTH;
    paintInRect(ctx, {
      height: canvasHeight,
      left: pane.viewportRect.left,
      top: pane.viewportRect.top,
      width: canvasWidth,
    }, () => {
      paintColumnHeaderCanvasContext({
        canvasHeight,
        canvasWidth,
        chrome,
        ctx,
        layout,
        pixelRatio,
        selection,
        surfaceWidth: pane.viewportRect.width,
        viewport: { scrollLeft: pane.sheetOffset },
        visibleWindow: {
          ...visibleWindow,
          colStart: pane.window.start,
          colEnd: pane.window.end,
        },
      });
    });
  }
}

function paintRowHeaders(
  ctx: GridCanvasContext2D,
  layout: GridLayoutMetrics,
  panes: readonly AxisHeaderRenderPane[],
  selection: HeaderSelectionState,
  chrome: RenderSurfaceChrome,
  visibleWindow: GridWindow,
  pixelRatio: number,
) {
  for (const pane of panes) {
    const canvasHeight = pane.viewportRect.height + HEADER_THIN_STROKE_WIDTH;
    const canvasWidth = chrome.rowHeaderWidth + HEADER_THIN_STROKE_WIDTH;
    paintInRect(ctx, {
      height: canvasHeight,
      left: pane.viewportRect.left,
      top: pane.viewportRect.top,
      width: canvasWidth,
    }, () => {
      paintRowHeaderCanvasContext({
        canvasHeight,
        canvasWidth,
        chrome,
        ctx,
        layout,
        pixelRatio,
        selection,
        surfaceHeight: pane.viewportRect.height,
        viewport: { scrollTop: pane.sheetOffset },
        visibleWindow: {
          ...visibleWindow,
          rowStart: pane.window.start,
          rowEnd: pane.window.end,
        },
      });
    });
  }
}

function paintPlacedOverlayCommands(
  ctx: GridCanvasContext2D,
  panes: readonly OverlayPaneConfig[],
  commands: readonly PlacedOverlayCanvasCommand[],
) {
  for (const pane of panes) {
    const paneCommands = toPaneCommands(commands, pane);
    if (paneCommands.length === 0) continue;

    paintInRect(ctx, pane.viewportRect, () => {
      paintOverlayCanvasContext(ctx, paneCommands);
    });
  }
}

function paintInRect(
  ctx: GridCanvasContext2D,
  rect: LayoutRect,
  paint: () => void,
) {
  if (rect.width <= 0 || rect.height <= 0) return;

  ctx.save();
  ctx.beginPath();
  ctx.rect(rect.left, rect.top, rect.width, rect.height);
  ctx.clip();
  ctx.translate(rect.left, rect.top);
  paint();
  ctx.restore();
}

function toPaneCommands(
  commands: readonly PlacedOverlayCanvasCommand[],
  pane: OverlayPaneConfig,
): OverlayCanvasCommand[] {
  return commands.flatMap((command) => {
    if (!isItemInPane(command, pane)) return [];
    return {
      ...command.command,
      rect: getPaneLocalRect(command.command.rect, command, pane),
    } as OverlayCanvasCommand;
  });
}

function getOverlayPane(
  pane: CellRenderPane,
  renderTransaction: Pick<GridRenderTransaction, "viewport">,
): OverlayPaneConfig {
  const stickyX = pane.frozenColumns;
  const stickyY = pane.frozenRows;

  return {
    scrollLeft: pane.sheetViewport.left,
    scrollTop: pane.sheetViewport.top,
    stickyLeftOffset: stickyX ? renderTransaction.viewport.scrollLeft : undefined,
    stickyTopOffset: stickyY ? renderTransaction.viewport.scrollTop : undefined,
    stickyX,
    stickyY,
    viewportRect: pane.viewportRect,
  };
}

function isItemInPane(
  item: OverlayPanePlacement,
  pane: Pick<OverlayPaneConfig, "stickyX" | "stickyY">,
): boolean {
  return (item.stickyX === true) === pane.stickyX
    && (item.stickyY === true) === pane.stickyY;
}

function getPaneLocalRect(
  rect: LayoutRect,
  item: OverlayPanePlacement,
  pane: Pick<OverlayPaneConfig, "scrollLeft" | "scrollTop">,
): LayoutRect {
  return getOverlayPaneLocalRect({
    ...rect,
    left: rect.left - pane.scrollLeft,
    top: rect.top - pane.scrollTop,
  }, item);
}

function getTransactionChrome(
  renderTransaction: Pick<GridRenderTransaction, "chrome" | "cornerHeaderRect">,
): RenderSurfaceChrome {
  return renderTransaction.chrome ?? {
    columnHeaderHeight: renderTransaction.cornerHeaderRect.height,
    rowHeaderWidth: renderTransaction.cornerHeaderRect.width,
  };
}
