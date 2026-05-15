import {
  useLayoutEffect,
  useRef,
  useState,
} from "react";
import {
  getGridContextMenuRootPosition,
  getInitialGridContextMenuRootPosition,
} from "./grid-context-menu-layout";
import type { GridContextMenuAnchorPoint } from "./spreadsheet-ui-renderer";

interface UseGridContextMenuPositionOptions {
  anchorPoint: GridContextMenuAnchorPoint;
}

export function useGridContextMenuPosition({
  anchorPoint,
}: UseGridContextMenuPositionOptions) {
  const rootRef = useRef<HTMLDivElement>(null);
  const [rootPosition, setRootPosition] = useState(() =>
    getInitialGridContextMenuRootPosition(anchorPoint)
  );

  useLayoutEffect(() => {
    if (typeof window === "undefined") return;

    setRootPosition(getGridContextMenuRootPosition({
      anchorPoint,
      menuRect: rootRef.current?.getBoundingClientRect(),
      viewportHeight: window.innerHeight,
      viewportWidth: window.innerWidth,
    }));
  }, [anchorPoint.x, anchorPoint.y]);

  return {
    rootPosition,
    rootRef,
  };
}
