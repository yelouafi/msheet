import { useCallback, useLayoutEffect, useRef } from "react";

interface UseRendererCanvasSurfaceInput<TSurface> {
  createSurface: (canvas: HTMLCanvasElement) => TSurface;
  paintSurface: (surface: TSurface) => void;
}

export function useRendererCanvasSurface<TSurface>({
  createSurface,
  paintSurface,
}: UseRendererCanvasSurfaceInput<TSurface>) {
  const surfaceRef = useRef<TSurface | null>(null);
  const attachCanvas = useCallback((canvas: HTMLCanvasElement | null) => {
    surfaceRef.current = canvas ? createSurface(canvas) : null;
  }, [createSurface]);

  useLayoutEffect(() => {
    const surface = surfaceRef.current;
    if (!surface) return;

    paintSurface(surface);
  }, [paintSurface]);

  return attachCanvas;
}
