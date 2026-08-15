export type MenuSubmenuPlacement = "right" | "bottom";

export interface MenuSubmenuPosition {
  left: number;
  top: number;
}

interface MenuSubmenuPositionInput {
  placement: MenuSubmenuPlacement;
  submenuHeight: number;
  submenuWidth: number;
  triggerRect: DOMRect;
  viewportHeight: number;
  viewportWidth: number;
  viewportPadding?: number;
}

export const MENU_SUBMENU_FALLBACK_HEIGHT = 160;
const MENU_SUBMENU_VIEWPORT_PADDING = 8;
const MENU_SUBMENU_GAP = 4;
const MENU_SUBMENU_HORIZONTAL_OVERLAP = 6;

export function getMenuSubmenuPosition({
  placement,
  submenuHeight,
  submenuWidth,
  triggerRect,
  viewportHeight,
  viewportWidth,
  viewportPadding = MENU_SUBMENU_VIEWPORT_PADDING,
}: MenuSubmenuPositionInput): MenuSubmenuPosition {
  if (placement === "bottom") {
    const openBelow = triggerRect.bottom + submenuHeight <= viewportHeight - viewportPadding;
    const left = Math.min(
      viewportWidth - submenuWidth - viewportPadding,
      Math.max(viewportPadding, triggerRect.left),
    );
    const top = openBelow
      ? Math.min(
          viewportHeight - submenuHeight - viewportPadding,
          triggerRect.bottom + MENU_SUBMENU_GAP,
        )
      : Math.max(
          viewportPadding,
          triggerRect.top - submenuHeight - MENU_SUBMENU_GAP,
        );

    return { left, top };
  }

  const openRight = triggerRect.right + submenuWidth <= viewportWidth - viewportPadding;
  const top = Math.min(
    viewportHeight - submenuHeight - viewportPadding,
    Math.max(viewportPadding, triggerRect.top - MENU_SUBMENU_GAP),
  );

  return {
    left: openRight
      ? triggerRect.right - MENU_SUBMENU_HORIZONTAL_OVERLAP
      : triggerRect.left - submenuWidth + MENU_SUBMENU_HORIZONTAL_OVERLAP,
    top,
  };
}
