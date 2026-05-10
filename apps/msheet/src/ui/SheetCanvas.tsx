import { memo, useLayoutEffect, useMemo, useRef } from "react";
import { COL_HEADER_HEIGHT, ROW_HEADER_WIDTH } from "./layout/grid-constants";
import type {
  GridLayoutMetrics,
  GridWindow,
} from "./spreadsheet-ui-layout";
import type { FreezePaneMetrics } from "./freeze-pane-layout";
import type { CellRenderPane, GridRenderTransaction } from "./spreadsheet-ui-renderer";
import { buildCanvasCells } from "./sheet-canvas-cell-model";
import {
  paintSheetCanvas,
  type SheetCanvasPaintCaches,
} from "./sheet-canvas-paint";
import { getCanvasTableRegions } from "./sheet-canvas-table-style";
import { useSheetCanvasStoreBridge } from "./use-sheet-canvas-store-bridge";
import type { RectBounds } from "./spreadsheet-ui-session";
import { GridStickyPane, getStickyPanePositionStyle } from "./GridStickyPane";

interface SheetCanvasProps {
  layout: GridLayoutMetrics;
  freeze: FreezePaneMetrics;
  renderTransaction: GridRenderTransaction;
  viewport: {
    scrollLeft: number;
    scrollTop: number;
    width: number;
    height: number;
  };
  fontVersion: number;
}

export const SheetCanvas = memo(function SheetCanvas({
  layout,
  freeze,
  renderTransaction,
  viewport,
  fontVersion,
}: SheetCanvasProps) {
  const paintCaches = useMemo<SheetCanvasPaintCaches>(() => ({
    textLayout: new Map(),
    fontMetrics: new Map(),
  }), [fontVersion]);
  const {
    activeCell,
    cellReader,
    displaySettings,
    renderKey,
    tables,
  } = useSheetCanvasStoreBridge();

  const tableRegions = useMemo(
    () => getCanvasTableRegions(tables, activeCell),
    [activeCell, tables],
  );

  const panes = useMemo(
    () => getSheetCanvasPanesFromTransaction({
      freeze,
      renderTransaction,
      viewport,
    }),
    [
      freeze.frozenColumns,
      freeze.frozenRows,
      renderTransaction,
      viewport.scrollLeft,
      viewport.scrollTop,
    ],
  );

  return (
    <>
      {panes.map((pane) => (
        <SheetCanvasPane
          key={pane.key}
          cellReader={cellReader}
          displaySettings={displaySettings}
          fontVersion={fontVersion}
          includeBounds={pane.includeBounds}
          layout={layout}
          pane={pane}
          paintCaches={paintCaches}
          renderKey={renderKey}
          tableRegions={tableRegions}
          tables={tables}
        />
      ))}
    </>
  );
});

interface SheetCanvasPaneConfig {
  key: string;
  height: number;
  includeBounds: (bounds: RectBounds) => boolean;
  scrollLeft: number;
  scrollTop: number;
  screenLeft: number;
  screenTop: number;
  stickyLeftOffset?: number;
  stickyTopOffset?: number;
  stickyX?: boolean;
  stickyY?: boolean;
  visibleWindow: GridWindow;
  width: number;
  zIndex: number;
}

interface SheetCanvasPaneProps {
  cellReader: ReturnType<typeof useSheetCanvasStoreBridge>["cellReader"];
  displaySettings: ReturnType<typeof useSheetCanvasStoreBridge>["displaySettings"];
  fontVersion: number;
  includeBounds: (bounds: RectBounds) => boolean;
  layout: GridLayoutMetrics;
  pane: SheetCanvasPaneConfig;
  paintCaches: SheetCanvasPaintCaches;
  renderKey: string;
  tableRegions: ReturnType<typeof getCanvasTableRegions>;
  tables: ReturnType<typeof useSheetCanvasStoreBridge>["tables"];
}

const SheetCanvasPane = memo(function SheetCanvasPane({
  cellReader,
  displaySettings,
  fontVersion,
  includeBounds,
  layout,
  pane,
  paintCaches,
  renderKey,
  tableRegions,
  tables,
}: SheetCanvasPaneProps) {
  const canvasRef = useRef<HTMLCanvasElement>(null);
  const cells = useMemo(
    () => buildCanvasCells(
      layout,
      pane.visibleWindow,
      displaySettings,
      cellReader,
      tables,
      includeBounds,
    ),
    [cellReader, displaySettings, includeBounds, layout, pane.visibleWindow, renderKey, tables],
  );

  useLayoutEffect(() => {
    const canvas = canvasRef.current;
    if (!canvas) return;

    const ctx = canvas.getContext("2d");
    if (!ctx) return;

    const dpr = globalThis.window?.devicePixelRatio || 1;
    const pixelWidth = Math.max(1, Math.round(pane.width * dpr));
    const pixelHeight = Math.max(1, Math.round(pane.height * dpr));
    if (canvas.width !== pixelWidth) {
      canvas.width = pixelWidth;
    }
    if (canvas.height !== pixelHeight) {
      canvas.height = pixelHeight;
    }

    ctx.setTransform(dpr, 0, 0, dpr, 0, 0);
    paintSheetCanvas(
      ctx,
      layout,
      cells,
      tableRegions,
      {
        scrollLeft: pane.scrollLeft,
        scrollTop: pane.scrollTop,
        width: pane.width,
        height: pane.height,
      },
      paintCaches,
    );
  }, [
    cells,
    layout,
    pane.height,
    pane.scrollLeft,
    pane.scrollTop,
    pane.width,
    tableRegions,
    fontVersion,
    paintCaches,
  ]);

  const stickyX = pane.stickyX === true;
  const stickyY = pane.stickyY === true;
  const placement = {
    stickyLeftOffset: pane.stickyLeftOffset,
    stickyTopOffset: pane.stickyTopOffset,
    stickyX,
    stickyY,
  };
  const canvas = (
    <canvas
      ref={canvasRef}
      data-testid="sheet-grid-canvas"
      aria-hidden="true"
      className="absolute pointer-events-none"
      style={{
        ...getStickyPanePositionStyle({
          left: pane.screenLeft,
          placement,
          top: pane.screenTop,
        }),
        width: `${pane.width}px`,
        height: `${pane.height}px`,
        zIndex: pane.zIndex,
      }}
    />
  );

  return (
    <GridStickyPane
      className="pointer-events-none"
      stickyX={stickyX}
      stickyY={stickyY}
      zIndex={pane.zIndex}
    >
      {canvas}
    </GridStickyPane>
  );
});

function getSheetCanvasPanesFromTransaction({
  freeze,
  renderTransaction,
  viewport,
}: {
  freeze: FreezePaneMetrics;
  renderTransaction: GridRenderTransaction;
  viewport: Pick<SheetCanvasProps["viewport"], "scrollLeft" | "scrollTop">;
}): SheetCanvasPaneConfig[] {
  return renderTransaction.cellPanes.map((pane) => getSheetCanvasPane(pane, viewport, freeze));
}

function getSheetCanvasPane(
  pane: CellRenderPane,
  viewport: Pick<SheetCanvasProps["viewport"], "scrollLeft" | "scrollTop">,
  freeze: FreezePaneMetrics,
): SheetCanvasPaneConfig {
  const stickyX = pane.frozenColumns;
  const stickyY = pane.frozenRows;

  return {
    key: pane.id,
    height: pane.viewportRect.height,
    includeBounds: (bounds) =>
      isBoundsInPane(bounds, pane, freeze),
    scrollLeft: pane.sheetViewport.left,
    scrollTop: pane.sheetViewport.top,
    screenLeft: pane.viewportRect.left - ROW_HEADER_WIDTH + viewport.scrollLeft,
    screenTop: pane.viewportRect.top - COL_HEADER_HEIGHT + viewport.scrollTop,
    stickyLeftOffset: stickyX ? viewport.scrollLeft : undefined,
    stickyTopOffset: stickyY ? viewport.scrollTop : undefined,
    stickyX,
    stickyY,
    visibleWindow: pane.window,
    width: pane.viewportRect.width,
    zIndex: getPaneZIndex(pane),
  };
}

function isBoundsInPane(
  bounds: RectBounds,
  pane: CellRenderPane,
  freeze: FreezePaneMetrics,
): boolean {
  const inFrozenRows = bounds.topLeft.row < freeze.frozenRows;
  const inFrozenColumns = bounds.topLeft.col < freeze.frozenColumns;

  return pane.frozenRows === inFrozenRows && pane.frozenColumns === inFrozenColumns;
}

function getPaneZIndex(pane: CellRenderPane): number {
  if (pane.id === "corner") return 3;
  if (pane.frozenColumns || pane.frozenRows) return 2;
  return 1;
}
