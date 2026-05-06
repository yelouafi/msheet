import {
  useLayoutEffect,
  useRef,
  useState,
} from "react";
import { FILTER_HEADER_MENU_WIDTH } from "./filter-header-menu-shell";

const VIEWPORT_PADDING = 8;

interface UseFilterHeaderMenuPositionArgs {
  deferredSearch: string;
  optionsCount: number;
  x: number;
  y: number;
}

export function useFilterHeaderMenuPosition({
  deferredSearch,
  optionsCount,
  x,
  y,
}: UseFilterHeaderMenuPositionArgs) {
  const rootRef = useRef<HTMLDivElement | null>(null);
  const [position, setPosition] = useState({ left: x, top: y });

  useLayoutEffect(() => {
    if (typeof window === "undefined") return;

    const menuHeight = rootRef.current?.offsetHeight ?? 640;
    const left = Math.min(
      window.innerWidth - FILTER_HEADER_MENU_WIDTH - VIEWPORT_PADDING,
      Math.max(VIEWPORT_PADDING, x),
    );
    const top = Math.min(
      window.innerHeight - menuHeight - VIEWPORT_PADDING,
      Math.max(VIEWPORT_PADDING, y),
    );
    setPosition({ left, top });
  }, [x, y, optionsCount, deferredSearch]);

  return {
    position,
    rootRef,
  };
}
