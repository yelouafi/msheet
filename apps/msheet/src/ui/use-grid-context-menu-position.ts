import { useLayoutEffect, useRef, useState } from "react";
import {
  getGridContextMenuPosition,
  getGridContextMenuSubmenuPosition,
  getInitialGridContextMenuSubmenuPosition,
} from "./grid-context-menu-layout";

interface UseGridContextMenuPositionOptions {
  x: number;
  y: number;
}

export function useGridContextMenuPosition({
  x,
  y,
}: UseGridContextMenuPositionOptions) {
  const rootRef = useRef<HTMLDivElement>(null);
  const pasteSpecialRef = useRef<HTMLDivElement>(null);
  const submenuRef = useRef<HTMLDivElement>(null);
  const [submenuOpen, setSubmenuOpen] = useState(false);
  const [position, setPosition] = useState({ left: x, top: y });
  const [submenuPosition, setSubmenuPosition] = useState(
    getInitialGridContextMenuSubmenuPosition,
  );

  useLayoutEffect(() => {
    if (typeof window === "undefined") return;

    setPosition(getGridContextMenuPosition({
      menuHeight: rootRef.current?.offsetHeight,
      viewportHeight: window.innerHeight,
      viewportWidth: window.innerWidth,
      x,
      y,
    }));
  }, [x, y]);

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
  }, [submenuOpen, position.left, position.top]);

  return {
    pasteSpecialRef,
    position,
    rootRef,
    setSubmenuOpen,
    submenuOpen,
    submenuPosition,
    submenuRef,
  };
}
