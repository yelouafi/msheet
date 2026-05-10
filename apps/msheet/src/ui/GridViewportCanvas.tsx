import { memo, useLayoutEffect, useMemo, useRef } from "react";
import {
  paintGridViewportFrame,
  type SheetCanvasPaintCaches,
  type TableResizePreview,
} from "@msheet/renderer";
import type { GridViewportState } from "./layout/grid-viewport-state";
import type { FreezePaneMetrics } from "./freeze-pane-layout";
import type { GridRenderTransaction } from "./spreadsheet-ui-renderer";
import type {
  GridLayoutMetrics,
  GridWindow,
} from "./spreadsheet-ui-layout";
import type { AutofillPlan } from "./spreadsheet-ui-session";
import type { GridFrameSourceSnapshot } from "./grid-frame-snapshot";
import { useGridFrameSnapshot } from "./use-grid-frame-snapshot";

interface GridViewportCanvasProps {
  fillPreview: AutofillPlan | null;
  fontVersion: number;
  freeze: FreezePaneMetrics;
  layout: GridLayoutMetrics;
  renderTransaction: GridRenderTransaction;
  source: GridFrameSourceSnapshot;
  tableResizePreview: TableResizePreview | null;
  viewport: GridViewportState;
  visibleWindow: GridWindow;
}

export const GridViewportCanvas = memo(function GridViewportCanvas({
  fillPreview,
  fontVersion,
  freeze,
  layout,
  renderTransaction,
  source,
  tableResizePreview,
  viewport,
  visibleWindow,
}: GridViewportCanvasProps) {
  const canvasRef = useRef<HTMLCanvasElement>(null);
  const paintCaches = useMemo<SheetCanvasPaintCaches>(() => ({
    textLayout: new Map(),
    fontMetrics: new Map(),
  }), [fontVersion]);
  const frameSnapshot = useGridFrameSnapshot({
    fillPreview,
    freeze,
    layout,
    renderTransaction,
    source,
    tableResizePreview,
    visibleWindow,
  });

  useLayoutEffect(() => {
    const canvas = canvasRef.current;
    if (!canvas) return;

    paintGridViewportFrame({
      canvas,
      frameModel: frameSnapshot,
      paintCaches,
      pixelRatio: getCanvasPixelRatio(),
    });
  }, [
    frameSnapshot,
    paintCaches,
  ]);

  return (
    <div
      className="sticky left-0 top-0 z-[1] h-0 w-0 pointer-events-none"
      aria-hidden="true"
    >
      <canvas
        ref={canvasRef}
        data-testid="grid-viewport-canvas"
        className="absolute left-0 top-0 pointer-events-none"
        style={{
          width: `${viewport.width}px`,
          height: `${viewport.height}px`,
        }}
      />
    </div>
  );
});

function getCanvasPixelRatio(): number {
  return globalThis.window?.devicePixelRatio || 1;
}
