export const GRID_CONTEXT_MENU_WIDTH = 256;
export const GRID_CONTEXT_MENU_SUBMENU_WIDTH = 172;

const GRID_CONTEXT_MENU_VIEWPORT_PADDING = 8;
const DEFAULT_CONTEXT_MENU_HEIGHT = 240;
const DEFAULT_SUBMENU_HEIGHT = 160;
const SUBMENU_VERTICAL_OFFSET = 4;
const SUBMENU_HORIZONTAL_OVERLAP = 6;

export interface GridContextMenuPosition {
  left: number;
  top: number;
}

interface GridContextMenuPositionInput {
  menuHeight?: number;
  viewportHeight: number;
  viewportWidth: number;
  x: number;
  y: number;
}

interface GridContextMenuSubmenuPositionInput {
  submenuHeight?: number;
  submenuWidth?: number;
  triggerRect: Pick<DOMRect, "right" | "top" | "width">;
  viewportHeight: number;
  viewportWidth: number;
}

export function getInitialGridContextMenuSubmenuPosition(): GridContextMenuPosition {
  return {
    left: GRID_CONTEXT_MENU_WIDTH - SUBMENU_HORIZONTAL_OVERLAP,
    top: 0,
  };
}

export function getGridContextMenuPosition({
  menuHeight = DEFAULT_CONTEXT_MENU_HEIGHT,
  viewportHeight,
  viewportWidth,
  x,
  y,
}: GridContextMenuPositionInput): GridContextMenuPosition {
  return {
    left: Math.min(
      viewportWidth - GRID_CONTEXT_MENU_WIDTH - GRID_CONTEXT_MENU_VIEWPORT_PADDING,
      Math.max(GRID_CONTEXT_MENU_VIEWPORT_PADDING, x),
    ),
    top: Math.min(
      viewportHeight - menuHeight - GRID_CONTEXT_MENU_VIEWPORT_PADDING,
      Math.max(GRID_CONTEXT_MENU_VIEWPORT_PADDING, y),
    ),
  };
}

export function getGridContextMenuSubmenuPosition({
  submenuHeight = DEFAULT_SUBMENU_HEIGHT,
  submenuWidth = GRID_CONTEXT_MENU_SUBMENU_WIDTH,
  triggerRect,
  viewportHeight,
  viewportWidth,
}: GridContextMenuSubmenuPositionInput): GridContextMenuPosition {
  const openRight = (
    triggerRect.right + submenuWidth
    <= viewportWidth - GRID_CONTEXT_MENU_VIEWPORT_PADDING
  );
  const viewportTop = Math.min(
    viewportHeight - submenuHeight - GRID_CONTEXT_MENU_VIEWPORT_PADDING,
    Math.max(GRID_CONTEXT_MENU_VIEWPORT_PADDING, triggerRect.top - SUBMENU_VERTICAL_OFFSET),
  );

  return {
    left: openRight
      ? triggerRect.width - SUBMENU_HORIZONTAL_OVERLAP
      : -submenuWidth + SUBMENU_HORIZONTAL_OVERLAP,
    top: viewportTop - triggerRect.top,
  };
}
