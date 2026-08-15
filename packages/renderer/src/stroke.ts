import type { LayoutRect } from "@msheet/grid-layout";
import { normalizePixelRatio } from "./canvas";

export type StrokeAxis = "horizontal" | "vertical";

export function snapThinStrokeRect(
  rect: LayoutRect,
  axis: StrokeAxis,
  pixelRatio: number = 1,
): LayoutRect {
  const thickness = axis === "horizontal" ? rect.height : rect.width;
  if (thickness > 1) return rect;

  const dpr = normalizePixelRatio(pixelRatio);
  const snappedThickness = Math.max(1 / dpr, Math.round(thickness * dpr) / dpr);
  const lateralStart = axis === "horizontal" ? rect.top : rect.left;
  const snappedLateralStart = Math.round(lateralStart * dpr) / dpr;

  return axis === "horizontal"
    ? {
        ...rect,
        top: snappedLateralStart,
        height: snappedThickness,
      }
    : {
        ...rect,
        left: snappedLateralStart,
        width: snappedThickness,
      };
}

export function coverGridSeamStrokeRect(
  rect: LayoutRect,
  axis: StrokeAxis,
  pixelRatio: number = 1,
): LayoutRect {
  if (axis === "horizontal") {
    const start = getSnappedThinSeamExtent(rect.left, "vertical", pixelRatio).start;
    const end = getSnappedThinSeamExtent(rect.left + rect.width, "vertical", pixelRatio).end;
    return {
      ...rect,
      left: start,
      width: end - start,
    };
  }

  const start = getSnappedThinSeamExtent(rect.top, "horizontal", pixelRatio).start;
  const end = getSnappedThinSeamExtent(rect.top + rect.height, "horizontal", pixelRatio).end;
  return {
    ...rect,
    top: start,
    height: end - start,
  };
}

function getSnappedThinSeamExtent(
  line: number,
  axis: StrokeAxis,
  pixelRatio: number,
): { start: number; end: number } {
  const snapped = snapThinStrokeRect(
    axis === "horizontal"
      ? { left: 0, top: line - 0.5, width: 1, height: 1 }
      : { left: line - 0.5, top: 0, width: 1, height: 1 },
    axis,
    pixelRatio,
  );

  return axis === "horizontal"
    ? {
        start: snapped.top,
        end: snapped.top + snapped.height,
      }
    : {
        start: snapped.left,
        end: snapped.left + snapped.width,
      };
}
