import {
  useEffect,
  type ClipboardEvent as ReactClipboardEvent,
  type KeyboardEvent as ReactKeyboardEvent,
  type MouseEvent as ReactMouseEvent,
  type RefObject,
} from "react";
import type { CellCoord } from "./spreadsheet-ui-session";

interface GridKeyboardClipboardHandlers {
  onKeyDown: (event: ReactKeyboardEvent<HTMLDivElement>) => void;
  onCopy: (event: ReactClipboardEvent<HTMLDivElement>) => void;
  onCut: (event: ReactClipboardEvent<HTMLDivElement>) => void;
  onPaste: (event: ReactClipboardEvent<HTMLDivElement>) => void;
}

interface GridMouseHandlers {
  onContextMenu?: (event: ReactMouseEvent<HTMLDivElement>) => void;
  onDoubleClick?: (event: ReactMouseEvent<HTMLDivElement>) => void;
  onMouseDown?: (event: ReactMouseEvent<HTMLDivElement>) => void;
  onMouseLeave?: () => void;
  onMouseMove?: (event: ReactMouseEvent<HTMLDivElement>) => void;
}

interface UseGridRootControllerOptions {
  editingCell: CellCoord | null;
  gridRef: RefObject<HTMLDivElement | null>;
  keyboardClipboardHandlers: GridKeyboardClipboardHandlers;
  mouseHandlers?: GridMouseHandlers;
  onScroll: () => void;
}

export function useGridRootController({
  editingCell,
  gridRef,
  keyboardClipboardHandlers,
  mouseHandlers,
  onScroll,
}: UseGridRootControllerOptions) {
  useEffect(() => {
    if (editingCell) return;
    gridRef.current?.focus();
  }, [editingCell, gridRef]);

  return {
    ref: gridRef,
    "data-testid": "grid-root",
    className: "min-w-0 flex-1 overflow-auto outline-none relative select-none",
    tabIndex: 0,
    onKeyDown: keyboardClipboardHandlers.onKeyDown,
    onCopy: keyboardClipboardHandlers.onCopy,
    onCut: keyboardClipboardHandlers.onCut,
    onPaste: keyboardClipboardHandlers.onPaste,
    onMouseDown: mouseHandlers?.onMouseDown,
    onMouseMove: mouseHandlers?.onMouseMove,
    onMouseLeave: mouseHandlers?.onMouseLeave,
    onDoubleClick: mouseHandlers?.onDoubleClick,
    onContextMenu: mouseHandlers?.onContextMenu,
    onScroll,
  };
}
