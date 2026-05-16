import type { LayoutRect } from "../spreadsheet-ui-layout";

export {
  createGridRendererLayoutMetrics as buildSheetLayoutMetrics,
  type GridRendererSessionLayoutSheet as SheetLayoutSource,
} from "../spreadsheet-ui-renderer";

export function rectToStyle(rect: LayoutRect): Record<"left" | "top" | "width" | "height", string> {
  return {
    left: `${rect.left}px`,
    top: `${rect.top}px`,
    width: `${rect.width}px`,
    height: `${rect.height}px`,
  };
}

export function snapThinStrokeRect(
  rect: LayoutRect,
  axis: "horizontal" | "vertical",
): LayoutRect {
  const thickness = axis === "horizontal" ? rect.height : rect.width;
  if (thickness > 1) return rect;

  const devicePixelRatio = typeof window === "undefined" ? 1 : (window.devicePixelRatio || 1);
  const snappedThickness = Math.max(1 / devicePixelRatio, Math.round(thickness * devicePixelRatio) / devicePixelRatio);
  const lateralStart = axis === "horizontal" ? rect.top : rect.left;
  const snappedLateralStart = Math.round(lateralStart * devicePixelRatio) / devicePixelRatio;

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

function getSnappedThinSeamExtent(
  line: number,
  axis: "horizontal" | "vertical",
): { start: number; end: number } {
  const snapped = snapThinStrokeRect(
    axis === "horizontal"
      ? { left: 0, top: line - 0.5, width: 1, height: 1 }
      : { left: line - 0.5, top: 0, width: 1, height: 1 },
    axis,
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

export function coverGridSeamStrokeRect(
  rect: LayoutRect,
  axis: "horizontal" | "vertical",
): LayoutRect {
  if (axis === "horizontal") {
    const start = getSnappedThinSeamExtent(rect.left, "vertical").start;
    const end = getSnappedThinSeamExtent(rect.left + rect.width, "vertical").end;
    return {
      ...rect,
      left: start,
      width: end - start,
    };
  }

  const start = getSnappedThinSeamExtent(rect.top, "horizontal").start;
  const end = getSnappedThinSeamExtent(rect.top + rect.height, "horizontal").end;
  return {
    ...rect,
    top: start,
    height: end - start,
  };
}
