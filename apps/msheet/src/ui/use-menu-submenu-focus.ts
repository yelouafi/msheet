import {
  useCallback,
  useEffect,
  useRef,
  type Dispatch,
  type RefObject,
  type SetStateAction,
} from "react";
import {
  focusMenuElement,
  focusRelativeMenuElement,
  getFocusableMenuElements,
} from "./menu-keyboard";

type MenuSubmenuFocusTarget = "first" | "last";

interface UseMenuSubmenuFocusOptions<TMenu extends HTMLElement> {
  open: boolean;
  setOpen: Dispatch<SetStateAction<boolean>>;
  submenuRef: RefObject<TMenu | null>;
}

function scheduleMenuFocus(callback: FrameRequestCallback) {
  if (typeof window === "undefined") return;
  const schedule = window.requestAnimationFrame
    ?? ((handler: FrameRequestCallback) => window.setTimeout(() => handler(0), 0));
  schedule(callback);
}

function getTargetFocusableElement(
  container: ParentNode | null,
  focusTarget: MenuSubmenuFocusTarget,
): HTMLElement | undefined {
  const items = container ? getFocusableMenuElements(container) : [];
  return focusTarget === "last" ? items[items.length - 1] : items[0];
}

export function useMenuSubmenuFocus<TMenu extends HTMLElement>({
  open,
  setOpen,
  submenuRef,
}: UseMenuSubmenuFocusOptions<TMenu>) {
  const pendingFocusRef = useRef<MenuSubmenuFocusTarget | null>(null);

  const focusItem = useCallback((
    focusTarget: MenuSubmenuFocusTarget,
    container: ParentNode | null = submenuRef.current,
  ) => {
    focusMenuElement(getTargetFocusableElement(container, focusTarget));
  }, [submenuRef]);

  const focusItemAfterFrame = useCallback((focusTarget: MenuSubmenuFocusTarget) => {
    scheduleMenuFocus(() => {
      focusItem(focusTarget);
    });
  }, [focusItem]);

  useEffect(() => {
    if (!open || !pendingFocusRef.current) return;

    const focusTarget = pendingFocusRef.current;
    pendingFocusRef.current = null;
    focusItemAfterFrame(focusTarget);
  }, [focusItemAfterFrame, open]);

  const openAndFocus = useCallback((focusTarget: MenuSubmenuFocusTarget = "first") => {
    if (open) {
      focusItemAfterFrame(focusTarget);
      return;
    }

    pendingFocusRef.current = focusTarget;
    setOpen(true);
  }, [focusItemAfterFrame, open, setOpen]);

  const focusRelativeItem = useCallback((direction: -1 | 1) => {
    const items = submenuRef.current
      ? getFocusableMenuElements(submenuRef.current)
      : [];
    focusRelativeMenuElement(
      items,
      document.activeElement instanceof HTMLElement ? document.activeElement : null,
      direction,
    );
  }, [submenuRef]);

  return {
    focusItem,
    focusRelativeItem,
    openAndFocus,
  };
}
