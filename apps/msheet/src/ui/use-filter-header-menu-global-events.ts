import { useEffect } from "react";
import {
  focusMenuElement,
  getOwnedMenuFocusableElements,
} from "./menu-keyboard";
import { FILTER_HEADER_MENU_OWNER_ID } from "./filter-header-menu-shell";
import { isOwnedMenuTarget } from "./filter-header-menu-utils";

interface UseFilterHeaderMenuGlobalEventsArgs {
  closeAndRestoreFocus: () => void;
  onClose: () => void;
}

export function useFilterHeaderMenuGlobalEvents({
  closeAndRestoreFocus,
  onClose,
}: UseFilterHeaderMenuGlobalEventsArgs) {
  useEffect(() => {
    const handlePointerDown = (event: PointerEvent) => {
      if ((event.target as HTMLElement | null)?.closest(`[data-menu-owned-by="${FILTER_HEADER_MENU_OWNER_ID}"]`)) {
        return;
      }
      onClose();
    };
    const handleKeyDown = (event: KeyboardEvent) => {
      if (event.key === "Escape") {
        const target = event.target instanceof HTMLElement ? event.target : null;
        if (target?.closest(`[data-menu-portal-owned-by="${FILTER_HEADER_MENU_OWNER_ID}"]`)) {
          return;
        }
        event.preventDefault();
        closeAndRestoreFocus();
        return;
      }

      if (event.key !== "Tab") return;
      if (!isOwnedMenuTarget(event.target, FILTER_HEADER_MENU_OWNER_ID)) return;

      const focusable = getOwnedMenuFocusableElements(FILTER_HEADER_MENU_OWNER_ID);
      if (focusable.length === 0) return;

      const activeElement = document.activeElement instanceof HTMLElement
        ? document.activeElement
        : null;
      const activeIndex = activeElement ? focusable.indexOf(activeElement) : -1;
      const shouldWrapBackward = event.shiftKey && activeIndex <= 0;
      const shouldWrapForward = !event.shiftKey && activeIndex === focusable.length - 1;
      if (!shouldWrapBackward && !shouldWrapForward && activeIndex !== -1) return;

      event.preventDefault();
      focusMenuElement(event.shiftKey ? focusable[focusable.length - 1] : focusable[0]);
    };
    const handleWindowChange = () => onClose();

    document.addEventListener("pointerdown", handlePointerDown);
    document.addEventListener("keydown", handleKeyDown);
    window.addEventListener("blur", handleWindowChange);
    window.addEventListener("resize", handleWindowChange);
    window.addEventListener("scroll", handleWindowChange, true);

    return () => {
      document.removeEventListener("pointerdown", handlePointerDown);
      document.removeEventListener("keydown", handleKeyDown);
      window.removeEventListener("blur", handleWindowChange);
      window.removeEventListener("resize", handleWindowChange);
      window.removeEventListener("scroll", handleWindowChange, true);
    };
  }, [closeAndRestoreFocus, onClose]);
}
