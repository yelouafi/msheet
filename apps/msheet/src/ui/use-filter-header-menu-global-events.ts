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
      if ((event.target as HTMLElement | null)?.closest(`[data-menu-owned-by="${FILTER_HEADER_MENU_OWNER_ID}"]`)) {
        return;
      }
      onClose();
    };
    const handleWindowChange = () => onClose();

    document.addEventListener("pointerdown", handlePointerDown);
    window.addEventListener("blur", handleWindowChange);
    window.addEventListener("resize", handleWindowChange);
    window.addEventListener("scroll", handleWindowChange, true);

    return () => {
      document.removeEventListener("pointerdown", handlePointerDown);
      window.removeEventListener("blur", handleWindowChange);
      window.removeEventListener("resize", handleWindowChange);
      window.removeEventListener("scroll", handleWindowChange, true);
    };
  }, [onClose]);
}
