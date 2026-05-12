import {
  useEffect,
  useRef,
  type ClipboardEvent as ReactClipboardEvent,
  type KeyboardEvent as ReactKeyboardEvent,
  type RefObject,
} from "react";
import type { CellCoord } from "./spreadsheet-ui-session";
import type { GridHeaderController } from "./use-grid-header-interactions";

interface GridKeyboardClipboardHandlers {
  onKeyDown: (event: ReactKeyboardEvent<HTMLDivElement>) => void;
  onCopy: (event: ReactClipboardEvent<HTMLDivElement>) => void;
  onCut: (event: ReactClipboardEvent<HTMLDivElement>) => void;
  onPaste: (event: ReactClipboardEvent<HTMLDivElement>) => void;
}

interface UseGridRootControllerOptions {
  editingCell: CellCoord | null;
  gridRef: RefObject<HTMLDivElement | null>;
  headerController?: GridHeaderController;
  keyboardClipboardHandlers: GridKeyboardClipboardHandlers;
  onScroll: () => void;
}

export function useGridRootController({
  editingCell,
  gridRef,
  headerController,
  keyboardClipboardHandlers,
  onScroll,
}: UseGridRootControllerOptions) {
  useEffect(() => {
    if (editingCell) return;
    gridRef.current?.focus();
  }, [editingCell, gridRef]);

  const headerControllerRef = useRef(headerController);
  headerControllerRef.current = headerController;

  useEffect(() => {
    const handleWindowMouseMove = (event: MouseEvent) => {
      headerControllerRef.current?.onWindowMouseMove(event);
    };
    const handleWindowMouseUp = () => {
      headerControllerRef.current?.onWindowMouseUp();
    };
    const handleWindowBlur = () => {
      headerControllerRef.current?.onWindowBlur();
    };

    document.addEventListener("mousemove", handleWindowMouseMove);
    document.addEventListener("mouseup", handleWindowMouseUp);
    window.addEventListener("blur", handleWindowBlur);

    return () => {
      document.removeEventListener("mousemove", handleWindowMouseMove);
      document.removeEventListener("mouseup", handleWindowMouseUp);
      window.removeEventListener("blur", handleWindowBlur);
    };
  }, []);

  return {
    ref: gridRef,
    "data-testid": "grid-root",
    className: "min-w-0 flex-1 overflow-auto outline-none relative select-none",
    tabIndex: 0,
    onKeyDown: keyboardClipboardHandlers.onKeyDown,
    onCopy: keyboardClipboardHandlers.onCopy,
    onCut: keyboardClipboardHandlers.onCut,
    onPaste: keyboardClipboardHandlers.onPaste,
    onMouseDown: headerController?.onMouseDown,
    onMouseMove: headerController?.onMouseMove,
    onMouseLeave: headerController?.onMouseLeave,
    onDoubleClick: headerController?.onDoubleClick,
    onContextMenu: headerController?.onContextMenu,
    onScroll,
  };
}
