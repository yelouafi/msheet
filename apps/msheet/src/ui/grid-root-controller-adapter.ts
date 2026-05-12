import type { HTMLAttributes } from "react";
import type {
  GridRootElementListener,
  GridRootGlobalListener,
} from "./use-grid-root-interaction-system";

export type GridRootElementListenerProps = Pick<
  HTMLAttributes<HTMLDivElement>,
  | "onContextMenu"
  | "onDoubleClick"
  | "onMouseDown"
  | "onMouseLeave"
  | "onMouseMove"
>;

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
