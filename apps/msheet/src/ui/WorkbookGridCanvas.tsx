import { useLayoutEffect, useMemo, useRef } from "react";
import { createGridViewportCanvasModel, createGridViewportCanvasSurfaceController,
  type createWorkbookGridFrame } from "@msheet/renderer";
import { GridViewportCanvas } from "./GridViewportCanvas";

interface WorkbookGridCanvasProps {
  model: ReturnType<typeof createWorkbookGridFrame>;
  /** Host font-loading revision invalidates renderer text measurements. */
  paintCacheKey?: unknown;
  pixelRatio?: number;
}

/** Mechanical canvas host for frames from the replacement session runtime. */
export function WorkbookGridCanvas({model, paintCacheKey, pixelRatio = globalThis.devicePixelRatio || 1}: WorkbookGridCanvasProps) {
  const canvasRef = useRef<HTMLCanvasElement | null>(null);
  const painter = useRef<ReturnType<typeof createGridViewportCanvasSurfaceController> | null>(null);
  const ratio = useRef(pixelRatio); ratio.current = pixelRatio;
  const canvasModel = useMemo(() => createGridViewportCanvasModel({frameModel: model.frame, scrollbarModel: model.scrollbarModel,
    foregroundCacheKey: model.foregroundCacheKey}), [model]);
  useLayoutEffect(() => {
    if (!canvasRef.current) return;
    painter.current = createGridViewportCanvasSurfaceController({canvas: canvasRef.current, getPixelRatio: () => ratio.current,
      createCacheCanvas: () => document.createElement("canvas")});
    return () => {painter.current = null;};
  }, []);
  useLayoutEffect(() => {
    painter.current?.paint({model: canvasModel, paintCacheKey});
  }, [canvasModel, paintCacheKey, pixelRatio]);
  return <GridViewportCanvas model={canvasModel} attachCanvasElement={element => {canvasRef.current = element;}} />;
}
