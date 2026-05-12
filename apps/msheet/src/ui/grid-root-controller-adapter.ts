import type {
  ClipboardEvent as ReactClipboardEvent,
  HTMLAttributes,
  KeyboardEvent as ReactKeyboardEvent,
  RefObject,
} from "react";
import type {
  GridRootElementListener,
  GridRootGlobalListener,
} from "./use-grid-root-interaction-system";

export interface GridRootKeyboardClipboardHandlers {
  onKeyDown: (event: ReactKeyboardEvent<HTMLDivElement>) => void;
  onCopy: (event: ReactClipboardEvent<HTMLDivElement>) => void;
  onCut: (event: ReactClipboardEvent<HTMLDivElement>) => void;
  onPaste: (event: ReactClipboardEvent<HTMLDivElement>) => void;
}

export type GridRootElementListenerProps = Pick<
  HTMLAttributes<HTMLDivElement>,
  | "onContextMenu"
  | "onDoubleClick"
  | "onMouseDown"
  | "onMouseLeave"
  | "onMouseMove"
>;

export type GridRootElementProps = GridRootElementListenerProps
  & Pick<
    HTMLAttributes<HTMLDivElement>,
    | "onCopy"
    | "onCut"
    | "onKeyDown"
    | "onPaste"
    | "onScroll"
  >
  & {
    "data-testid": string;
    className: string;
    ref: RefObject<HTMLDivElement | null>;
    tabIndex: number;
  };

export interface GridRootElementPropsInput {
  gridRef: RefObject<HTMLDivElement | null>;
  keyboardClipboardHandlers: GridRootKeyboardClipboardHandlers;
  onScroll: () => void;
  rootElementListeners: readonly GridRootElementListener[];
}

export function getGridRootElementListenerProps(
  listeners: readonly GridRootElementListener[],
): GridRootElementListenerProps {
  const props: Partial<GridRootElementListenerProps> = {};

  for (const listener of listeners) {
    switch (listener.type) {
      case "contextmenu":
        props.onContextMenu = listener.handler;
        break;
      case "dblclick":
        props.onDoubleClick = listener.handler;
        break;
      case "mousedown":
        props.onMouseDown = listener.handler;
        break;
      case "mouseleave":
        props.onMouseLeave = listener.handler;
        break;
      case "mousemove":
        props.onMouseMove = listener.handler;
        break;
    }
  }

  return props as GridRootElementListenerProps;
}

export function getGridRootElementProps({
  gridRef,
  keyboardClipboardHandlers,
  onScroll,
  rootElementListeners,
}: GridRootElementPropsInput): GridRootElementProps {
  return {
    ref: gridRef,
    "data-testid": "grid-root",
    className: "min-w-0 flex-1 overflow-auto outline-none relative select-none",
    tabIndex: 0,
    onKeyDown: keyboardClipboardHandlers.onKeyDown,
    onCopy: keyboardClipboardHandlers.onCopy,
    onCut: keyboardClipboardHandlers.onCut,
    onPaste: keyboardClipboardHandlers.onPaste,
    ...getGridRootElementListenerProps(rootElementListeners),
    onScroll,
  };
}

function getGridRootGlobalListenerTarget(
  target: GridRootGlobalListener["target"],
) {
  return target === "document" ? document : window;
}

export function attachGridRootGlobalListeners(
  listeners: readonly GridRootGlobalListener[],
) {
  for (const listener of listeners) {
    getGridRootGlobalListenerTarget(listener.target).addEventListener(
      listener.type,
      listener.handler as EventListener,
    );
  }

  return () => {
    for (const listener of listeners) {
      getGridRootGlobalListenerTarget(listener.target).removeEventListener(
        listener.type,
        listener.handler as EventListener,
      );
    }
  };
}
