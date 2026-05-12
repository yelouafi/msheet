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
  paintSheetCanvasContext,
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
  pointerEvents: "auto";
  position: "absolute";
  top: string;
  width: string;
}

export interface GridViewportCanvasElementModelInput {
  viewport: GridFrameModel["renderTransaction"]["viewport"];
}

export interface GridViewportCanvasHostModel {
  canvas: GridViewportCanvasElementModel;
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
  frameModel: GridFrameModel;
  host: GridViewportCanvasHostModel;
  paintCacheKey?: unknown;
  scrollbarModel?: GridRootScrollbarModel;
  viewport: GridFrameModel["renderTransaction"]["viewport"];
}

export interface GridViewportCanvasModelInput {
  frameModel: GridFrameModel;
  paintCacheKey?: unknown;
  scrollbarModel?: GridRootScrollbarModel;
}

export interface GridViewportCanvasPaintInput {
  canvas: GridCanvasSurface;
  cellPanes: readonly GridViewportCellPanePaintModel[];
  headerSelection: HeaderSelectionState;
  layout: GridLayoutMetrics;
  overlayCommandGroups: readonly (readonly PlacedOverlayCanvasCommand[])[];
  paintCaches: SheetCanvasPaintCaches;
  pixelRatio?: number;
  renderTransaction: GridRenderTransaction;
  scrollbarModel?: GridRootScrollbarModel;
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
  getPixelRatio?: GridViewportCanvasPixelRatioProvider;
}

export interface GridViewportCanvasSurfacePaintInput {
  model: GridViewportCanvasModel;
  paintCacheKey?: unknown;
}

export interface GridViewportFramePaintInput {
  canvas: GridCanvasSurface;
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

const GRID_VIEWPORT_CANVAS_ROOT_CLASS_NAME = "sticky left-0 top-0 z-[1] h-0 w-0";
const GRID_VIEWPORT_CANVAS_CLASS_NAME = "absolute left-0 top-0 pointer-events-auto";
const GRID_VIEWPORT_CANVAS_TEST_ID = "grid-viewport-canvas";

export function createGridViewportCanvasModel({
  frameModel,
  paintCacheKey,
  scrollbarModel,
}: GridViewportCanvasModelInput): GridViewportCanvasModel {
  const viewport = frameModel.renderTransaction.viewport;

  return {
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
  viewport,
}: GridViewportCanvasElementModelInput): GridViewportCanvasElementModel {
  return {
    className: GRID_VIEWPORT_CANVAS_CLASS_NAME,
    style: {
      height: `${viewport.height}px`,
      left: "0",
      pointerEvents: "auto",
      position: "absolute",
      top: "0",
      width: `${viewport.width}px`,
    },
    testId: GRID_VIEWPORT_CANVAS_TEST_ID,
  };
}

export function createGridViewportCanvasSurfaceController({
  canvas,
  getPixelRatio = getDefaultGridViewportCanvasPixelRatio,
}: GridViewportCanvasSurfaceControllerInput): GridViewportCanvasSurfaceController {
  let hasPaintCacheKey = false;
  let paintCacheKey: unknown;
  let paintCaches = createSheetCanvasPaintCaches();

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
      }

      paintGridViewportCanvasModel({
        canvas,
        model,
        paintCaches,
        pixelRatio: getPixelRatio(),
      });
    },
  };
}

export function paintGridViewportCanvasModel({
  canvas,
  model,
  paintCaches,
  pixelRatio = 1,
}: GridViewportCanvasModelPaintInput) {
  paintGridViewportFrame({
    canvas,
    frameModel: model.frameModel,
    paintCaches,
    pixelRatio,
    scrollbarModel: model.scrollbarModel,
  });
}

function getDefaultGridViewportCanvasPixelRatio(): number {
  return 1;
}

export function paintGridViewportFrame({
  canvas,
  frameModel,
  paintCaches,
  pixelRatio = 1,
  scrollbarModel,
}: GridViewportFramePaintInput) {
  paintGridViewportCanvas({
    canvas,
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
  headerSelection,
  layout,
  overlayCommandGroups,
  paintCaches,
  pixelRatio = 1,
  renderTransaction,
  scrollbarModel,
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
    headerSelection,
    layout,
    overlayCommandGroups,
    paintCaches,
    pixelRatio,
    renderTransaction,
    scrollbarModel,
    tableRegions,
    visibleWindow,
  });
}

export function paintGridViewportCanvasContext({
  cellPanes,
  ctx,
  headerSelection,
  layout,
  overlayCommandGroups,
  paintCaches,
  pixelRatio = 1,
  renderTransaction,
  scrollbarModel,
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

  for (const { cells, pane } of cellPanes) {
    paintInRect(ctx, pane.viewportRect, () => {
      paintSheetCanvasContext(
        ctx,
        layout,
        cells,
        tableRegions,
        {
          height: pane.viewportRect.height,
          scrollLeft: pane.sheetViewport.left,
          scrollTop: pane.sheetViewport.top,
          width: pane.viewportRect.width,
        },
        paintCaches,
        pixelRatio,
      );
    });
  }

  for (const commands of overlayCommandGroups) {
    paintPlacedOverlayCommands(ctx, overlayPanes, commands);
  }

  paintInRect(ctx, renderTransaction.sheetSurfaceRect, () => {
    paintOverlayCanvasContext(ctx, freezeDividerCommands);
  });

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
  if (scrollbarModel) {
    paintGridRootScrollbarCanvasContext({
      ctx,
      scrollbarModel,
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
  renderTransaction: Pick<GridRenderTransaction, "cornerHeaderRect">,
): RenderSurfaceChrome {
  return {
    columnHeaderHeight: renderTransaction.cornerHeaderRect.height,
    rowHeaderWidth: renderTransaction.cornerHeaderRect.width,
  };
}
