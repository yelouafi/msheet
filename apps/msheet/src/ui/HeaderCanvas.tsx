import { memo, useLayoutEffect, useRef } from "react";
import { COL_HEADER_HEIGHT, ROW_HEADER_WIDTH } from "./layout/grid-constants";
import type { GridViewportState } from "./layout/grid-viewport-state";
import type { GridLayoutMetrics, GridWindow } from "./spreadsheet-ui-layout";
import type { AxisHeaderRenderPane, GridRenderTransaction } from "./spreadsheet-ui-renderer";
import {
  HEADER_THIN_STROKE_WIDTH,
  paintColumnHeaderCanvas,
  paintCornerHeaderCanvas,
  paintRowHeaderCanvas,
} from "@msheet/renderer";
import { useHeaderCanvasSelection } from "./use-header-canvas-store-bridge";
import { GridStickyPane, getStickyPanePositionStyle } from "./GridStickyPane";

const RENDER_CHROME = {
  columnHeaderHeight: COL_HEADER_HEIGHT,
  rowHeaderWidth: ROW_HEADER_WIDTH,
};

export const CornerHeaderCanvas = memo(function CornerHeaderCanvas() {
  const canvasRef = useRef<HTMLCanvasElement>(null);
  const canvasWidth = ROW_HEADER_WIDTH + HEADER_THIN_STROKE_WIDTH;
  const canvasHeight = COL_HEADER_HEIGHT + HEADER_THIN_STROKE_WIDTH;

  useLayoutEffect(() => {
    const canvas = canvasRef.current;
    if (!canvas) return;

    paintCornerHeaderCanvas({
      canvas,
      canvasHeight,
      canvasWidth,
      chrome: RENDER_CHROME,
      pixelRatio: getCanvasPixelRatio(),
    });
  }, [canvasHeight, canvasWidth]);

  return (
    <canvas
      ref={canvasRef}
      data-testid="corner-header-canvas"
      aria-hidden="true"
      className="absolute top-0 left-0 pointer-events-none"
      style={{
        width: `${canvasWidth}px`,
        height: `${canvasHeight}px`,
      }}
    />
  );
});

export const ColumnHeaderCanvas = memo(function ColumnHeaderCanvas({
  layout,
  renderTransaction,
  viewport,
  visibleWindow,
}: {
  layout: GridLayoutMetrics;
  renderTransaction: GridRenderTransaction;
  viewport: GridViewportState;
  visibleWindow: GridWindow;
}) {
  const selection = useHeaderCanvasSelection();
  const canvasHeight = COL_HEADER_HEIGHT + HEADER_THIN_STROKE_WIDTH;
  const panes = renderTransaction.columnHeaderPanes.map((pane) =>
    getColumnHeaderCanvasPaneConfig(pane, viewport, visibleWindow)
  );

  return (
    <>
      {panes.map((pane) => (
        <ColumnHeaderCanvasPane
          key={pane.key}
          canvasHeight={canvasHeight}
          canvasWidth={pane.width}
          layout={layout}
          scrollLeft={pane.scrollLeft}
          screenLeft={pane.screenLeft}
          selection={selection}
          stickyLeftOffset={pane.stickyLeftOffset}
          stickyX={pane.stickyX}
          surfaceWidth={pane.surfaceWidth}
          viewport={viewport}
          visibleWindow={pane.visibleWindow}
        />
      ))}
    </>
  );
});

export const RowHeaderCanvas = memo(function RowHeaderCanvas({
  layout,
  renderTransaction,
  viewport,
  visibleWindow,
}: {
  layout: GridLayoutMetrics;
  renderTransaction: GridRenderTransaction;
  viewport: GridViewportState;
  visibleWindow: GridWindow;
}) {
  const selection = useHeaderCanvasSelection();
  const canvasWidth = ROW_HEADER_WIDTH + HEADER_THIN_STROKE_WIDTH;
  const panes = renderTransaction.rowHeaderPanes.map((pane) =>
    getRowHeaderCanvasPaneConfig(pane, viewport, visibleWindow)
  );

  return (
    <>
      {panes.map((pane) => (
        <RowHeaderCanvasPane
          key={pane.key}
          canvasHeight={pane.height}
          canvasWidth={canvasWidth}
          layout={layout}
          scrollTop={pane.scrollTop}
          screenTop={pane.screenTop}
          selection={selection}
          stickyTopOffset={pane.stickyTopOffset}
          stickyY={pane.stickyY}
          surfaceHeight={pane.surfaceHeight}
          viewport={viewport}
          visibleWindow={pane.visibleWindow}
        />
      ))}
    </>
  );
});

interface ColumnHeaderCanvasPaneConfig {
  key: string;
  screenLeft: number;
  scrollLeft: number;
  stickyLeftOffset?: number;
  stickyX?: boolean;
  surfaceWidth: number;
  visibleWindow: GridWindow;
  width: number;
}

function getColumnHeaderCanvasPaneConfig(
  pane: AxisHeaderRenderPane,
  viewport: Pick<GridViewportState, "scrollLeft">,
  visibleWindow: GridWindow,
): ColumnHeaderCanvasPaneConfig {
  return {
    key: pane.frozen ? "frozen" : "body",
    screenLeft: pane.viewportRect.left - ROW_HEADER_WIDTH + viewport.scrollLeft,
    scrollLeft: pane.sheetOffset,
    stickyLeftOffset: pane.frozen ? viewport.scrollLeft : undefined,
    stickyX: pane.frozen,
    surfaceWidth: pane.viewportRect.width,
    visibleWindow: {
      ...visibleWindow,
      colStart: pane.window.start,
      colEnd: pane.window.end,
    },
    width: pane.viewportRect.width + HEADER_THIN_STROKE_WIDTH,
  };
}

interface RowHeaderCanvasPaneConfig {
  height: number;
  key: string;
  screenTop: number;
  scrollTop: number;
  stickyTopOffset?: number;
  stickyY?: boolean;
  surfaceHeight: number;
  visibleWindow: GridWindow;
}

function getRowHeaderCanvasPaneConfig(
  pane: AxisHeaderRenderPane,
  viewport: Pick<GridViewportState, "scrollTop">,
  visibleWindow: GridWindow,
): RowHeaderCanvasPaneConfig {
  return {
    height: pane.viewportRect.height + HEADER_THIN_STROKE_WIDTH,
    key: pane.frozen ? "frozen" : "body",
    screenTop: pane.viewportRect.top - COL_HEADER_HEIGHT + viewport.scrollTop,
    scrollTop: pane.sheetOffset,
    stickyTopOffset: pane.frozen ? viewport.scrollTop : undefined,
    stickyY: pane.frozen,
    surfaceHeight: pane.viewportRect.height,
    visibleWindow: {
      ...visibleWindow,
      rowStart: pane.window.start,
      rowEnd: pane.window.end,
    },
  };
}

function ColumnHeaderCanvasPane({
  canvasHeight,
  canvasWidth,
  layout,
  scrollLeft,
  screenLeft,
  selection,
  stickyLeftOffset,
  stickyX,
  surfaceWidth,
  viewport,
  visibleWindow,
}: {
  canvasHeight: number;
  canvasWidth: number;
  layout: GridLayoutMetrics;
  scrollLeft: number;
  screenLeft: number;
  selection: ReturnType<typeof useHeaderCanvasSelection>;
  stickyLeftOffset?: number;
  stickyX?: boolean;
  surfaceWidth: number;
  viewport: GridViewportState;
  visibleWindow: GridWindow;
}) {
  const canvasRef = useRef<HTMLCanvasElement>(null);

  useLayoutEffect(() => {
    const canvas = canvasRef.current;
    if (!canvas) return;

    paintColumnHeaderCanvas({
      canvas,
      canvasHeight,
      canvasWidth,
      chrome: RENDER_CHROME,
      layout,
      pixelRatio: getCanvasPixelRatio(),
      selection,
      surfaceWidth,
      viewport: { ...viewport, scrollLeft },
      visibleWindow,
    });
  }, [
    canvasHeight,
    canvasWidth,
    layout,
    layout.columnBoundaries,
    scrollLeft,
    selection,
    surfaceWidth,
    viewport,
    visibleWindow,
    visibleWindow.colEnd,
    visibleWindow.colStart,
  ]);

  const placement = { stickyLeftOffset, stickyX };
  const canvas = (
    <canvas
      ref={canvasRef}
      data-testid="column-header-canvas"
      aria-hidden="true"
      className="absolute top-0 z-[1] pointer-events-none"
      style={{
        ...getStickyPanePositionStyle({
          left: screenLeft,
          placement,
          top: 0,
        }),
        width: `${canvasWidth}px`,
        height: `${canvasHeight}px`,
      }}
    />
  );

  return (
    <GridStickyPane
      className="top-0 pointer-events-none"
      stickyX={stickyX}
      zIndex={1}
    >
      {canvas}
    </GridStickyPane>
  );
}

function RowHeaderCanvasPane({
  canvasHeight,
  canvasWidth,
  layout,
  scrollTop,
  screenTop,
  selection,
  stickyTopOffset,
  stickyY,
  surfaceHeight,
  viewport,
  visibleWindow,
}: {
  canvasHeight: number;
  canvasWidth: number;
  layout: GridLayoutMetrics;
  scrollTop: number;
  screenTop: number;
  selection: ReturnType<typeof useHeaderCanvasSelection>;
  stickyTopOffset?: number;
  stickyY?: boolean;
  surfaceHeight: number;
  viewport: GridViewportState;
  visibleWindow: GridWindow;
}) {
  const canvasRef = useRef<HTMLCanvasElement>(null);

  useLayoutEffect(() => {
    const canvas = canvasRef.current;
    if (!canvas) return;

    paintRowHeaderCanvas({
      canvas,
      canvasHeight,
      canvasWidth,
      chrome: RENDER_CHROME,
      layout,
      pixelRatio: getCanvasPixelRatio(),
      selection,
      surfaceHeight,
      viewport: { ...viewport, scrollTop },
      visibleWindow,
    });
  }, [
    canvasHeight,
    canvasWidth,
    layout,
    layout.rowBoundaries,
    scrollTop,
    selection,
    surfaceHeight,
    viewport,
    visibleWindow,
    visibleWindow.rowEnd,
    visibleWindow.rowStart,
  ]);

  const placement = { stickyTopOffset, stickyY };
  const canvas = (
    <canvas
      ref={canvasRef}
      data-testid="row-header-canvas"
      aria-hidden="true"
      className="absolute left-0 z-[1] pointer-events-none"
      style={{
        ...getStickyPanePositionStyle({
          left: 0,
          placement,
          top: screenTop,
        }),
        width: `${canvasWidth}px`,
        height: `${canvasHeight}px`,
      }}
    />
  );

  return (
    <GridStickyPane
      className="left-0 pointer-events-none"
      stickyY={stickyY}
      zIndex={1}
    >
      {canvas}
    </GridStickyPane>
  );
}

function getCanvasPixelRatio(): number {
  return globalThis.window?.devicePixelRatio || 1;
}
