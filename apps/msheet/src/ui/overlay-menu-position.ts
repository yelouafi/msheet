export const OVERLAY_MENU_VIEWPORT_PADDING = 8;

export interface OverlayMenuPosition {
  left: number;
  top: number;
}

export interface OverlayMenuPoint {
  x: number;
  y: number;
}

export interface OverlayMenuSize {
  height: number;
  width: number;
}

export interface OverlayMenuViewportSize {
  height: number;
  width: number;
}

export interface OverlayMenuRect {
  height: number;
  width: number;
}

export interface OverlayMenuTriggerRect {
  bottom: number;
  left: number;
  right: number;
  top: number;
  width: number;
}

export interface PointOverlayMenuPositionInput {
  fallbackSize: OverlayMenuSize;
  menuRect?: OverlayMenuRect | null;
  point: OverlayMenuPoint;
  viewportPadding?: number;
  viewportSize: OverlayMenuViewportSize;
}

export interface SubmenuOverlayMenuPositionInput {
  fallbackSize: OverlayMenuSize;
  horizontalOverlap: number;
  menuRect?: OverlayMenuRect | null;
  triggerRect: Pick<OverlayMenuTriggerRect, "right" | "top" | "width">;
  verticalOffset: number;
  viewportPadding?: number;
  viewportSize: OverlayMenuViewportSize;
}

export interface DropdownOverlayMenuPositionInput {
  fallbackSize: OverlayMenuSize;
  gap: number;
  hostRect?: Pick<DOMRect, "left" | "top"> | null;
  menuRect?: OverlayMenuRect | null;
  triggerRect: Pick<OverlayMenuTriggerRect, "bottom" | "right" | "top">;
  viewportPadding?: number;
  viewportSize: OverlayMenuViewportSize;
}

export function getPointOverlayMenuPosition({
  fallbackSize,
  menuRect,
  point,
  viewportPadding = OVERLAY_MENU_VIEWPORT_PADDING,
  viewportSize,
}: PointOverlayMenuPositionInput): OverlayMenuPosition {
  const size = getOverlayMenuSize({
    fallbackSize,
    menuRect,
  });

  return {
    left: clampOverlayMenuStart({
      overlaySize: size.width,
      preferredStart: point.x,
      viewportPadding,
      viewportSize: viewportSize.width,
    }),
    top: clampOverlayMenuStart({
      overlaySize: size.height,
      preferredStart: point.y,
      viewportPadding,
      viewportSize: viewportSize.height,
    }),
  };
}

export function getSubmenuOverlayMenuPosition({
  fallbackSize,
  horizontalOverlap,
  menuRect,
  triggerRect,
  verticalOffset,
  viewportPadding = OVERLAY_MENU_VIEWPORT_PADDING,
  viewportSize,
}: SubmenuOverlayMenuPositionInput): OverlayMenuPosition {
  const size = getOverlayMenuSize({
    fallbackSize,
    menuRect,
  });
  const openRight = triggerRect.right + size.width
    <= viewportSize.width - viewportPadding;
  const viewportTop = clampOverlayMenuStart({
    overlaySize: size.height,
    preferredStart: triggerRect.top - verticalOffset,
    viewportPadding,
    viewportSize: viewportSize.height,
  });

  return {
    left: openRight
      ? triggerRect.width - horizontalOverlap
      : -size.width + horizontalOverlap,
    top: viewportTop - triggerRect.top,
  };
}

export function getDropdownOverlayMenuPosition({
  fallbackSize,
  gap,
  hostRect,
  menuRect,
  triggerRect,
  viewportPadding = OVERLAY_MENU_VIEWPORT_PADDING,
  viewportSize,
}: DropdownOverlayMenuPositionInput): OverlayMenuPosition {
  const size = getOverlayMenuSize({
    fallbackSize,
    menuRect,
  });
  const preferredLeft = triggerRect.right - size.width;
  const viewportLeft = clampOverlayMenuStart({
    overlaySize: size.width,
    preferredStart: preferredLeft,
    viewportPadding,
    viewportSize: viewportSize.width,
  });
  const preferredTop = triggerRect.bottom + gap;
  const opensBelow = preferredTop + size.height
    <= viewportSize.height - viewportPadding;
  const viewportTop = opensBelow
    ? preferredTop
    : Math.max(
        viewportPadding,
        triggerRect.top - size.height - gap,
      );

  return {
    left: viewportLeft - (hostRect?.left ?? 0),
    top: viewportTop - (hostRect?.top ?? 0),
  };
}

function getOverlayMenuSize({
  fallbackSize,
  menuRect,
}: {
  fallbackSize: OverlayMenuSize;
  menuRect?: OverlayMenuRect | null;
}): OverlayMenuSize {
  return {
    height: menuRect?.height || fallbackSize.height,
    width: menuRect?.width || fallbackSize.width,
  };
}

function clampOverlayMenuStart({
  overlaySize,
  preferredStart,
  viewportPadding,
  viewportSize,
}: {
  overlaySize: number;
  preferredStart: number;
  viewportPadding: number;
  viewportSize: number;
}): number {
  const maxStart = Math.max(
    viewportPadding,
    viewportSize - overlaySize - viewportPadding,
  );

  return Math.min(
    maxStart,
    Math.max(viewportPadding, preferredStart),
  );
}
