import type { GridResizePreview } from "./grid-resize-model";
import type { GridOverlayViewModelBase } from "./grid-sheet-overlay-view-model";

export interface GridResizeOverlayRootRect {
  height: number;
  left: number;
  top: number;
  width: number;
}

export interface GridResizeOverlayRect {
  height: number;
  left: number;
  top: number;
  transform: "translateX(-1px)" | "translateY(-1px)";
  width: number;
}

export interface GridResizeOverlayPoint {
  left: number;
  top: number;
}

export interface GridResizeOverlayViewModel
  extends GridOverlayViewModelBase<"resize-preview"> {
  axis: GridResizePreview["axis"];
  badgePosition: GridResizeOverlayPoint;
  cursor: "col-resize" | "row-resize";
  guideRect: GridResizeOverlayRect;
  label: string;
  preview: GridResizePreview;
}

export interface CreateGridResizeOverlayViewModelInput {
  preview: GridResizePreview | null;
  rootRect: GridResizeOverlayRootRect | null;
}

export function createGridResizeOverlayViewModel({
  preview,
  rootRect,
}: CreateGridResizeOverlayViewModelInput): GridResizeOverlayViewModel | null {
  if (!preview || !rootRect) return null;

  if (preview.axis === "column") {
    return {
      axis: preview.axis,
      badgePosition: {
        left: preview.currentClientPos + 8,
        top: rootRect.top + 8,
      },
      cursor: "col-resize",
      guideRect: {
        height: rootRect.height,
        left: preview.currentClientPos,
        top: rootRect.top,
        transform: "translateX(-1px)",
        width: 2,
      },
      id: `resize-preview:${preview.axis}`,
      kind: "resize-preview",
      label: `${preview.size}px`,
      preview,
    };
  }

  return {
    axis: preview.axis,
    badgePosition: {
      left: rootRect.left + 8,
      top: preview.currentClientPos + 8,
    },
    cursor: "row-resize",
    guideRect: {
      height: 2,
      left: rootRect.left,
      top: preview.currentClientPos,
      transform: "translateY(-1px)",
      width: rootRect.width,
    },
    id: `resize-preview:${preview.axis}`,
    kind: "resize-preview",
    label: `${preview.size}px`,
    preview,
  };
}
