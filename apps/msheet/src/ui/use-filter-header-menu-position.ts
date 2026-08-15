import {
  useLayoutEffect,
  useRef,
  useState,
  type RefObject,
} from "react";
import type {
  GridFilterHeaderMenuAnchorViewModel,
} from "./spreadsheet-ui-renderer";
import type {
  WorksheetFilterSort,
  WorksheetFilterTarget,
} from "./spreadsheet-ui-session";
import { FILTER_HEADER_MENU_WIDTH } from "./filter-header-menu-shell";
import { getPointOverlayMenuPosition } from "./overlay-menu-position";

type FilterHeaderMenuAnchor = GridFilterHeaderMenuAnchorViewModel<
  WorksheetFilterTarget,
  WorksheetFilterSort
>;

interface UseFilterHeaderMenuPositionArgs {
  anchor: FilterHeaderMenuAnchor;
  deferredSearch: string;
  optionsCount: number;
  overlayHostRef: RefObject<HTMLElement | null>;
}

export function useFilterHeaderMenuPosition({
  anchor,
  deferredSearch,
  optionsCount,
  overlayHostRef,
}: UseFilterHeaderMenuPositionArgs) {
  const rootRef = useRef<HTMLDivElement | null>(null);
  const [position, setPosition] = useState(() =>
    getViewportMenuPosition(anchor, overlayHostRef)
  );

  useLayoutEffect(() => {
    if (typeof window === "undefined") return;

    const target = getViewportMenuPosition(anchor, overlayHostRef);
    setPosition(getPointOverlayMenuPosition({
      fallbackSize: {
        height: 640,
        width: FILTER_HEADER_MENU_WIDTH,
      },
      menuRect: rootRef.current?.getBoundingClientRect(),
      point: {
        x: target.left,
        y: target.top,
      },
      viewportSize: {
        height: window.innerHeight,
        width: window.innerWidth,
      },
    }));
  }, [
    anchor.position.left,
    anchor.position.top,
    deferredSearch,
    optionsCount,
    overlayHostRef,
  ]);

  return {
    position,
    rootRef,
  };
}

function getViewportMenuPosition(
  anchor: FilterHeaderMenuAnchor,
  overlayHostRef: RefObject<HTMLElement | null>,
) {
  const hostRect = overlayHostRef.current?.getBoundingClientRect();

  return {
    left: (hostRect?.left ?? 0) + anchor.position.left,
    top: (hostRect?.top ?? 0) + anchor.position.top,
  };
}
