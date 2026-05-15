import type { GridContextMenuAnchorPoint } from "./spreadsheet-ui-renderer";

export const GRID_CONTEXT_MENU_MIN_WIDTH = 256;
export const GRID_CONTEXT_MENU_PASTE_SPECIAL_SUBMENU_MIN_WIDTH = 172;
export const GRID_CONTEXT_MENU_TABLE_SUBMENU_MIN_WIDTH = 244;

const GRID_CONTEXT_MENU_VIEWPORT_PADDING = 8;
const DEFAULT_CONTEXT_MENU_HEIGHT = 240;
const DEFAULT_SUBMENU_HEIGHT = 160;
const SUBMENU_VERTICAL_OFFSET = 4;
const SUBMENU_HORIZONTAL_OVERLAP = 6;

export interface GridContextMenuPosition {
  left: number;
  top: number;
}

interface GridContextMenuRootPositionInput {
  anchorPoint: GridContextMenuAnchorPoint;
  menuRect?: Pick<DOMRect, "height" | "width"> | null;
  viewportHeight: number;
  viewportWidth: number;
}

interface GridContextMenuSubmenuPositionInput {
  fallbackWidth: number;
  submenuRect?: Pick<DOMRect, "height" | "width"> | null;
  triggerRect: Pick<DOMRect, "right" | "top" | "width">;
  viewportHeight: number;
  viewportWidth: number;
}

export function getInitialGridContextMenuRootPosition(
  anchorPoint: GridContextMenuAnchorPoint,
): GridContextMenuPosition {
  return {
    left: anchorPoint.x,
    top: anchorPoint.y,
  };
}

export function getGridContextMenuRootPosition({
  anchorPoint,
  menuRect,
  viewportHeight,
  viewportWidth,
}: GridContextMenuRootPositionInput): GridContextMenuPosition {
  const menuHeight = menuRect?.height || DEFAULT_CONTEXT_MENU_HEIGHT;
  const menuWidth = menuRect?.width || GRID_CONTEXT_MENU_MIN_WIDTH;

  return {
    left: clampOverlayStart(anchorPoint.x, menuWidth, viewportWidth),
    top: clampOverlayStart(anchorPoint.y, menuHeight, viewportHeight),
  };
}

export function getInitialGridContextMenuSubmenuPosition(): GridContextMenuPosition {
  return {
    left: GRID_CONTEXT_MENU_MIN_WIDTH - SUBMENU_HORIZONTAL_OVERLAP,
    top: 0,
  };
}

export function getGridContextMenuSubmenuPosition({
  fallbackWidth,
  submenuRect,
  triggerRect,
  viewportHeight,
  viewportWidth,
}: GridContextMenuSubmenuPositionInput): GridContextMenuPosition {
  const submenuHeight = submenuRect?.height || DEFAULT_SUBMENU_HEIGHT;
  const submenuWidth = submenuRect?.width || fallbackWidth;
  const openRight = (
    triggerRect.right + submenuWidth
    <= viewportWidth - GRID_CONTEXT_MENU_VIEWPORT_PADDING
  );
  const viewportTop = clampOverlayStart(
    triggerRect.top - SUBMENU_VERTICAL_OFFSET,
    submenuHeight,
    viewportHeight,
  );

  return {
    left: openRight
      ? triggerRect.width - SUBMENU_HORIZONTAL_OVERLAP
      : -submenuWidth + SUBMENU_HORIZONTAL_OVERLAP,
    top: viewportTop - triggerRect.top,
  };
}

function clampOverlayStart(
  preferredStart: number,
  overlaySize: number,
  viewportSize: number,
): number {
  const maxStart = Math.max(
    GRID_CONTEXT_MENU_VIEWPORT_PADDING,
    viewportSize - overlaySize - GRID_CONTEXT_MENU_VIEWPORT_PADDING,
  );

  return Math.min(
    maxStart,
    Math.max(GRID_CONTEXT_MENU_VIEWPORT_PADDING, preferredStart),
  );
}
