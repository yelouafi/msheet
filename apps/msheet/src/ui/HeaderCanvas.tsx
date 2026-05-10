import { memo, useLayoutEffect, useRef } from "react";
import { COL_HEADER_HEIGHT, ROW_HEADER_WIDTH } from "./layout/grid-constants";
import type { FreezePaneMetrics } from "./freeze-pane-layout";
import type { GridViewportState } from "./layout/grid-viewport-state";
import type { GridLayoutMetrics, GridWindow } from "./spreadsheet-ui-layout";
import {
  HEADER_THIN_STROKE_WIDTH,
  paintColumnHeaderCanvas,
  paintCornerHeaderCanvas,
  paintRowHeaderCanvas,
} from "./header-canvas-paint";
import { useHeaderCanvasSelection } from "./use-header-canvas-store-bridge";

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
  freeze,
  layout,
  viewport,
  visibleWindow,
}: {
  freeze: FreezePaneMetrics;
  layout: GridLayoutMetrics;
  viewport: GridViewportState;
  visibleWindow: GridWindow;
}) {
  const selection = useHeaderCanvasSelection();
  const surfaceWidth = Math.max(0, viewport.width - ROW_HEADER_WIDTH);
  const canvasHeight = COL_HEADER_HEIGHT + HEADER_THIN_STROKE_WIDTH;
  const bodyWidth = Math.max(0, surfaceWidth - freeze.width);
  const panes = [];

  if (bodyWidth > 0) {
    panes.push({
      key: "body",
      width: bodyWidth + HEADER_THIN_STROKE_WIDTH,
      surfaceWidth: bodyWidth,
      scrollLeft: viewport.scrollLeft + freeze.width,
      screenLeft: viewport.scrollLeft + freeze.width,
      visibleWindow: {
        ...visibleWindow,
        colStart: Math.max(visibleWindow.colStart, freeze.frozenColumns),
      },
    });
  }

  if (freeze.frozenColumns > 0 && freeze.width > 0) {
    panes.push({
      key: "frozen",
      width: freeze.width + HEADER_THIN_STROKE_WIDTH,
      surfaceWidth: freeze.width,
      scrollLeft: 0,
      screenLeft: viewport.scrollLeft,
      stickyLeftOffset: viewport.scrollLeft,
      stickyX: true,
      visibleWindow: {
        ...visibleWindow,
        colStart: 0,
        colEnd: freeze.frozenColumns - 1,
      },
    });
  }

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
  freeze,
  layout,
  viewport,
  visibleWindow,
}: {
  freeze: FreezePaneMetrics;
  layout: GridLayoutMetrics;
  viewport: GridViewportState;
  visibleWindow: GridWindow;
}) {
  const selection = useHeaderCanvasSelection();
  const surfaceHeight = Math.max(0, viewport.height - COL_HEADER_HEIGHT);
  const canvasWidth = ROW_HEADER_WIDTH + HEADER_THIN_STROKE_WIDTH;
  const bodyHeight = Math.max(0, surfaceHeight - freeze.height);
  const panes = [];

  if (bodyHeight > 0) {
    panes.push({
      key: "body",
      height: bodyHeight + HEADER_THIN_STROKE_WIDTH,
      surfaceHeight: bodyHeight,
      scrollTop: viewport.scrollTop + freeze.height,
      screenTop: viewport.scrollTop + freeze.height,
      visibleWindow: {
        ...visibleWindow,
        rowStart: Math.max(visibleWindow.rowStart, freeze.frozenRows),
      },
    });
  }

  if (freeze.frozenRows > 0 && freeze.height > 0) {
    panes.push({
      key: "frozen",
      height: freeze.height + HEADER_THIN_STROKE_WIDTH,
      surfaceHeight: freeze.height,
      scrollTop: 0,
      screenTop: viewport.scrollTop,
      stickyTopOffset: viewport.scrollTop,
      stickyY: true,
      visibleWindow: {
        ...visibleWindow,
        rowStart: 0,
        rowEnd: freeze.frozenRows - 1,
      },
    });
  }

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
      layout,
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

  const canvas = (
    <canvas
      ref={canvasRef}
      data-testid="column-header-canvas"
      aria-hidden="true"
      className="absolute top-0 z-[1] pointer-events-none"
      style={{
        left: `${stickyX ? screenLeft - (stickyLeftOffset ?? 0) : screenLeft}px`,
        width: `${canvasWidth}px`,
        height: `${canvasHeight}px`,
      }}
    />
  );

  if (!stickyX) return canvas;

  return (
    <div
      className="sticky top-0 pointer-events-none"
      style={{
        left: `${ROW_HEADER_WIDTH}px`,
        width: 0,
        height: 0,
        zIndex: 1,
      }}
    >
      {canvas}
    </div>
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
      layout,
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

  const canvas = (
    <canvas
      ref={canvasRef}
      data-testid="row-header-canvas"
      aria-hidden="true"
      className="absolute left-0 z-[1] pointer-events-none"
      style={{
        top: `${stickyY ? screenTop - (stickyTopOffset ?? 0) : screenTop}px`,
        width: `${canvasWidth}px`,
        height: `${canvasHeight}px`,
      }}
    />
  );

  if (!stickyY) return canvas;

  return (
    <div
      className="sticky left-0 pointer-events-none"
      style={{
        top: `${COL_HEADER_HEIGHT}px`,
        width: 0,
        height: 0,
        zIndex: 1,
      }}
    >
      {canvas}
    </div>
  );
}
