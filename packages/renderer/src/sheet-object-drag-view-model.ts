import type { LayoutRect } from "@msheet/grid-layout";

export type GridSheetObjectResizeHandle =
  | "n"
  | "ne"
  | "e"
  | "se"
  | "s"
  | "sw"
  | "w"
  | "nw";

export interface GridSheetObjectDragPreview {
  deltaX: number;
  deltaY: number;
  handle: GridSheetObjectResizeHandle | null;
  mode: "move" | "resize";
}

const MIN_SHEET_OBJECT_SIZE = 24;

export function resolveGridSheetObjectDragPreviewRect(
  rect: LayoutRect,
  preview: GridSheetObjectDragPreview | null,
): LayoutRect {
  if (!preview) return rect;
  if (preview.mode === "move") {
    return {
      ...rect,
      left: rect.left + preview.deltaX,
      top: rect.top + preview.deltaY,
    };
  }

  return resolveGridSheetObjectResizeRect(
    rect,
    preview.deltaX,
    preview.deltaY,
    preview.handle ?? "se",
  );
}

export function resolveGridSheetObjectResizeRect(
  rect: LayoutRect,
  deltaX: number,
  deltaY: number,
  handle: GridSheetObjectResizeHandle,
): LayoutRect {
  const right = rect.left + rect.width;
  const bottom = rect.top + rect.height;
  let left = rect.left;
  let top = rect.top;
  let width = rect.width;
  let height = rect.height;

  if (handle.includes("w")) {
    left = Math.min(right - MIN_SHEET_OBJECT_SIZE, rect.left + deltaX);
    width = right - left;
  } else if (handle.includes("e")) {
    width = Math.max(MIN_SHEET_OBJECT_SIZE, rect.width + deltaX);
  }

  if (handle.includes("n")) {
    top = Math.min(bottom - MIN_SHEET_OBJECT_SIZE, rect.top + deltaY);
    height = bottom - top;
  } else if (handle.includes("s")) {
    height = Math.max(MIN_SHEET_OBJECT_SIZE, rect.height + deltaY);
  }

  return {
    ...rect,
    left,
    top,
    width,
    height,
  };
}
