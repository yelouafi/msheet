import { useEffect } from "react";
import { FILTER_HEADER_MENU_OWNER_ID } from "./filter-header-menu-shell";

interface UseFilterHeaderMenuGlobalEventsArgs {
  onClose: () => void;
}

export function useFilterHeaderMenuGlobalEvents({
  onClose,
}: UseFilterHeaderMenuGlobalEventsArgs) {
  useEffect(() => {
    const handlePointerDown = (event: PointerEvent) => {
      if (isFilterHeaderMenuOwnedTarget(event.target)) return;
      onClose();
    };
    const handleScroll = (event: Event) => {
      if (isFilterHeaderMenuOwnedTarget(event.target)) return;
      onClose();
    };
    const handleWindowChange = () => onClose();

    document.addEventListener("pointerdown", handlePointerDown);
    window.addEventListener("blur", handleWindowChange);
    window.addEventListener("resize", handleWindowChange);
    window.addEventListener("scroll", handleScroll, true);

    return () => {
      document.removeEventListener("pointerdown", handlePointerDown);
      window.removeEventListener("blur", handleWindowChange);
      window.removeEventListener("resize", handleWindowChange);
      window.removeEventListener("scroll", handleScroll, true);
    };
  }, [onClose]);
}

function isFilterHeaderMenuOwnedTarget(target: EventTarget | null): boolean {
  return target instanceof Element
    && Boolean(target.closest(
      `[data-menu-owned-by="${FILTER_HEADER_MENU_OWNER_ID}"]`,
    ));
}
