import { useLayoutEffect, useRef, useState } from "react";
import {
  getGridContextMenuSubmenuPosition,
  getInitialGridContextMenuSubmenuPosition,
} from "./grid-context-menu-layout";
import type { GridContextMenuRootRect } from "./spreadsheet-ui-renderer";

interface UseGridContextMenuPositionOptions {
  rootRect: GridContextMenuRootRect;
}

export function useGridContextMenuPosition({
  rootRect,
}: UseGridContextMenuPositionOptions) {
  const rootRef = useRef<HTMLDivElement>(null);
  const pasteSpecialRef = useRef<HTMLDivElement>(null);
  const submenuRef = useRef<HTMLDivElement>(null);
  const [submenuOpen, setSubmenuOpen] = useState(false);
  const [submenuPosition, setSubmenuPosition] = useState(
    getInitialGridContextMenuSubmenuPosition,
  );

  useLayoutEffect(() => {
    if (!submenuOpen || typeof window === "undefined") return;

    const trigger = pasteSpecialRef.current;
    if (!trigger) return;

    setSubmenuPosition(getGridContextMenuSubmenuPosition({
      submenuHeight: submenuRef.current?.offsetHeight,
      triggerRect: trigger.getBoundingClientRect(),
      viewportHeight: window.innerHeight,
        viewportWidth: window.innerWidth,
      }));
  }, [rootRect.left, rootRect.top, submenuOpen]);

  return {
    pasteSpecialRef,
    rootRef,
    setSubmenuOpen,
    submenuOpen,
    submenuPosition,
    submenuRef,
  };
}
