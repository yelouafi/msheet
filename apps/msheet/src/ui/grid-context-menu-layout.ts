import type { GridContextMenuAnchorPoint } from "./spreadsheet-ui-renderer";
import {
  getPointOverlayMenuPosition,
  getSubmenuOverlayMenuPosition,
} from "./overlay-menu-position";

export const GRID_CONTEXT_MENU_MIN_WIDTH = 256;
export const GRID_CONTEXT_MENU_PASTE_SPECIAL_SUBMENU_MIN_WIDTH = 172;
export const GRID_CONTEXT_MENU_TABLE_SUBMENU_MIN_WIDTH = 244;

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
  return getPointOverlayMenuPosition({
    fallbackSize: {
      height: DEFAULT_CONTEXT_MENU_HEIGHT,
      width: GRID_CONTEXT_MENU_MIN_WIDTH,
    },
    menuRect,
    point: anchorPoint,
    viewportSize: {
      height: viewportHeight,
      width: viewportWidth,
    },
  });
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
  return getSubmenuOverlayMenuPosition({
    fallbackSize: {
      height: DEFAULT_SUBMENU_HEIGHT,
      width: fallbackWidth,
    },
    horizontalOverlap: SUBMENU_HORIZONTAL_OVERLAP,
    menuRect: submenuRect,
    triggerRect,
    verticalOffset: SUBMENU_VERTICAL_OFFSET,
    viewportSize: {
      height: viewportHeight,
      width: viewportWidth,
    },
  });
}
