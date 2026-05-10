import { memo, useLayoutEffect, useMemo, useRef } from "react";
import { COL_HEADER_HEIGHT, ROW_HEADER_WIDTH } from "./layout/grid-constants";
import type {
  GridLayoutMetrics,
  GridWindow,
} from "./spreadsheet-ui-layout";
import type { FreezePaneMetrics } from "./freeze-pane-layout";
import { buildCanvasCells } from "./sheet-canvas-cell-model";
import {
  paintSheetCanvas,
  type SheetCanvasPaintCaches,
} from "./sheet-canvas-paint";
import { getCanvasTableRegions } from "./sheet-canvas-table-style";
import { useSheetCanvasStoreBridge } from "./use-sheet-canvas-store-bridge";
import type { RectBounds } from "./spreadsheet-ui-session";

interface SheetCanvasProps {
  layout: GridLayoutMetrics;
  freeze: FreezePaneMetrics;
  viewport: {
    scrollLeft: number;
    scrollTop: number;
    width: number;
    height: number;
  };
  visibleWindow: GridWindow;
  fontVersion: number;
}

export const SheetCanvas = memo(function SheetCanvas({
  layout,
  freeze,
  viewport,
  visibleWindow,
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

  const surfaceWidth = Math.max(0, viewport.width - ROW_HEADER_WIDTH);
  const surfaceHeight = Math.max(0, viewport.height - COL_HEADER_HEIGHT);
  const tableRegions = useMemo(
    () => getCanvasTableRegions(tables, activeCell),
    [activeCell, tables],
  );

  const panes = useMemo(
    () => getSheetCanvasPanes({
      freeze,
      surfaceHeight,
      surfaceWidth,
      viewport,
      visibleWindow,
    }),
    [
      freeze.frozenColumns,
      freeze.frozenRows,
      freeze.height,
      freeze.width,
      surfaceHeight,
      surfaceWidth,
      viewport.scrollLeft,
      viewport.scrollTop,
      visibleWindow,
      visibleWindow.colEnd,
      visibleWindow.colStart,
      visibleWindow.rowEnd,
      visibleWindow.rowStart,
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
  const canvas = (
    <canvas
      ref={canvasRef}
      data-testid="sheet-grid-canvas"
      aria-hidden="true"
      className="absolute pointer-events-none"
      style={{
        left: `${stickyX ? pane.screenLeft - (pane.stickyLeftOffset ?? 0) : pane.screenLeft}px`,
        top: `${stickyY ? pane.screenTop - (pane.stickyTopOffset ?? 0) : pane.screenTop}px`,
        width: `${pane.width}px`,
        height: `${pane.height}px`,
        zIndex: pane.zIndex,
      }}
    />
  );

  if (!stickyX && !stickyY) return canvas;

  return (
    <div
      className="sticky pointer-events-none"
      style={{
        left: stickyX ? `${ROW_HEADER_WIDTH}px` : undefined,
        top: stickyY ? `${COL_HEADER_HEIGHT}px` : undefined,
        width: 0,
        height: 0,
        zIndex: pane.zIndex,
      }}
    >
      {canvas}
    </div>
  );
});

function getSheetCanvasPanes({
  freeze,
  surfaceHeight,
  surfaceWidth,
  viewport,
  visibleWindow,
}: {
  freeze: FreezePaneMetrics;
  surfaceHeight: number;
  surfaceWidth: number;
  viewport: Pick<SheetCanvasProps["viewport"], "scrollLeft" | "scrollTop">;
  visibleWindow: GridWindow;
}): SheetCanvasPaneConfig[] {
  const bodyWidth = Math.max(0, surfaceWidth - freeze.width);
  const bodyHeight = Math.max(0, surfaceHeight - freeze.height);
  const panes: SheetCanvasPaneConfig[] = [];

  if (bodyWidth > 0 && bodyHeight > 0) {
    panes.push({
      key: "body",
      height: bodyHeight,
      includeBounds: (bounds) =>
        bounds.topLeft.row >= freeze.frozenRows && bounds.topLeft.col >= freeze.frozenColumns,
      scrollLeft: viewport.scrollLeft + freeze.width,
      scrollTop: viewport.scrollTop + freeze.height,
      screenLeft: viewport.scrollLeft + freeze.width,
      screenTop: viewport.scrollTop + freeze.height,
      visibleWindow,
      width: bodyWidth,
      zIndex: 1,
    });
  }

  if (freeze.frozenRows > 0 && freeze.height > 0 && bodyWidth > 0) {
    panes.push({
      key: "top",
      height: freeze.height,
      includeBounds: (bounds) =>
        bounds.topLeft.row < freeze.frozenRows && bounds.topLeft.col >= freeze.frozenColumns,
      scrollLeft: viewport.scrollLeft + freeze.width,
      scrollTop: 0,
      screenLeft: viewport.scrollLeft + freeze.width,
      screenTop: viewport.scrollTop,
      stickyTopOffset: viewport.scrollTop,
      stickyY: true,
      visibleWindow: {
        rowStart: 0,
        rowEnd: freeze.frozenRows - 1,
        colStart: visibleWindow.colStart,
        colEnd: visibleWindow.colEnd,
      },
      width: bodyWidth,
      zIndex: 2,
    });
  }

  if (freeze.frozenColumns > 0 && freeze.width > 0 && bodyHeight > 0) {
    panes.push({
      key: "left",
      height: bodyHeight,
      includeBounds: (bounds) =>
        bounds.topLeft.row >= freeze.frozenRows && bounds.topLeft.col < freeze.frozenColumns,
      scrollLeft: 0,
      scrollTop: viewport.scrollTop + freeze.height,
      screenLeft: viewport.scrollLeft,
      screenTop: viewport.scrollTop + freeze.height,
      stickyLeftOffset: viewport.scrollLeft,
      stickyX: true,
      visibleWindow: {
        rowStart: visibleWindow.rowStart,
        rowEnd: visibleWindow.rowEnd,
        colStart: 0,
        colEnd: freeze.frozenColumns - 1,
      },
      width: freeze.width,
      zIndex: 2,
    });
  }

  if (freeze.frozenRows > 0 && freeze.frozenColumns > 0 && freeze.width > 0 && freeze.height > 0) {
    panes.push({
      key: "corner",
      height: freeze.height,
      includeBounds: (bounds) =>
        bounds.topLeft.row < freeze.frozenRows && bounds.topLeft.col < freeze.frozenColumns,
      scrollLeft: 0,
      scrollTop: 0,
      screenLeft: viewport.scrollLeft,
      screenTop: viewport.scrollTop,
      stickyLeftOffset: viewport.scrollLeft,
      stickyTopOffset: viewport.scrollTop,
      stickyX: true,
      stickyY: true,
      visibleWindow: {
        rowStart: 0,
        rowEnd: freeze.frozenRows - 1,
        colStart: 0,
        colEnd: freeze.frozenColumns - 1,
      },
      width: freeze.width,
      zIndex: 3,
    });
  }

  return panes;
}
