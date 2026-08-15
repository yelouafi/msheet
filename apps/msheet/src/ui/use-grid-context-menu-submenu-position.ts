import {
  useLayoutEffect,
  useState,
  type RefObject,
} from "react";
import {
  getGridContextMenuSubmenuPosition,
  getInitialGridContextMenuSubmenuPosition,
} from "./grid-context-menu-layout";

interface UseGridContextMenuSubmenuPositionOptions {
  fallbackWidth: number;
  open: boolean;
  submenuRef: RefObject<HTMLDivElement | null>;
  triggerRef: RefObject<HTMLDivElement | null>;
}

export function useGridContextMenuSubmenuPosition({
  fallbackWidth,
  open,
  submenuRef,
  triggerRef,
}: UseGridContextMenuSubmenuPositionOptions) {
  const [submenuPosition, setSubmenuPosition] = useState(
    getInitialGridContextMenuSubmenuPosition,
  );

  useLayoutEffect(() => {
    if (!open || typeof window === "undefined") return;

    const trigger = triggerRef.current;
    if (!trigger) return;

    setSubmenuPosition(getGridContextMenuSubmenuPosition({
      fallbackWidth,
      submenuRect: submenuRef.current?.getBoundingClientRect(),
      triggerRect: trigger.getBoundingClientRect(),
      viewportHeight: window.innerHeight,
      viewportWidth: window.innerWidth,
    }));
  }, [fallbackWidth, open, submenuRef, triggerRef]);

  return submenuPosition;
}
