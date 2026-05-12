import type {
  ClipboardEvent as ReactClipboardEvent,
  CSSProperties,
  HTMLAttributes,
  KeyboardEvent as ReactKeyboardEvent,
  RefObject,
  UIEvent as ReactUIEvent,
} from "react";
import type { FreezePaneMetrics } from "./freeze-pane-layout";
import { COL_HEADER_HEIGHT, ROW_HEADER_WIDTH } from "./layout/grid-constants";
import type { GridLayoutMetrics } from "./spreadsheet-ui-layout";
import type { GridViewportSizeSnapshot } from "./spreadsheet-ui-renderer";
import type {
  GridRootElementListener,
  GridRootGlobalListener,
  GridRootScrollController,
  GridRootSurfaceController,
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
  rootElementListeners: readonly GridRootElementListener[];
  scrollController: GridRootScrollController;
}

export interface GridRootFocusInput {
  gridRef: RefObject<HTMLDivElement | null>;
  isEditingCell: boolean;
}

export interface GridViewportMeasurementController {
  attachResizeListener: (handler: () => void) => () => void;
  getFallbackSize: () => GridViewportSizeSnapshot;
  measureSize: () => GridViewportSizeSnapshot | null;
}

export interface GridViewportMeasurementControllerInput {
  gridRef: RefObject<HTMLElement | null>;
}

export interface GridViewportSizeHost {
  getBoundingClientRect: () => Pick<DOMRectReadOnly, "height" | "width">;
}

export type GridSurfaceElementProps = Pick<
  HTMLAttributes<HTMLDivElement>,
  | "className"
  | "onContextMenu"
  | "onDoubleClick"
  | "onPointerDown"
  | "onPointerLeave"
  | "onPointerMove"
> & {
  "data-testid": string;
  style: CSSProperties;
};

export interface GridSurfaceElementPropsInput {
  freeze: FreezePaneMetrics;
  layout: GridLayoutMetrics;
  surfaceController: GridRootSurfaceController;
}

function getGridRootElementListenerProps(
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
  rootElementListeners,
  scrollController,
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
    onScroll: (event) => {
      scrollController.onScroll(getGridRootScrollSnapshot(event));
    },
  };
}

function getGridRootScrollSnapshot(event: ReactUIEvent<HTMLDivElement>) {
  return {
    scrollLeft: event.currentTarget.scrollLeft,
    scrollTop: event.currentTarget.scrollTop,
  };
}

export function createGridViewportMeasurementController({
  gridRef,
}: GridViewportMeasurementControllerInput): GridViewportMeasurementController {
  return {
    attachResizeListener: attachGridViewportResizeListener,
    getFallbackSize: getGridViewportFallbackSize,
    measureSize: () => getGridViewportSizeSnapshot(gridRef.current),
  };
}

export function getGridViewportSizeSnapshot(
  grid: GridViewportSizeHost | null,
): GridViewportSizeSnapshot | null {
  if (!grid) return null;

  const rect = grid.getBoundingClientRect();
  return {
    width: rect.width,
    height: rect.height,
  };
}

export function getGridViewportFallbackSize(): GridViewportSizeSnapshot {
  if (typeof window === "undefined") {
    return {
      width: 0,
      height: 0,
    };
  }

  return {
    width: window.innerWidth,
    height: window.innerHeight,
  };
}

export function attachGridViewportResizeListener(handler: () => void) {
  if (typeof window === "undefined") return () => {};

  window.addEventListener("resize", handler);
  return () => {
    window.removeEventListener("resize", handler);
  };
}

export function syncGridRootFocus({
  gridRef,
  isEditingCell,
}: GridRootFocusInput) {
  if (isEditingCell) return;
  gridRef.current?.focus();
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

export function getGridSurfaceElementProps({
  freeze,
  layout,
  surfaceController,
}: GridSurfaceElementPropsInput): GridSurfaceElementProps {
  return {
    "data-testid": "grid-surface",
    className: "absolute z-[2] select-none",
    onPointerDown: surfaceController.onPointerDown,
    onPointerLeave: surfaceController.onPointerLeave,
    onPointerMove: surfaceController.onPointerMove,
    onDoubleClick: surfaceController.onDoubleClick,
    onContextMenu: surfaceController.onContextMenu,
    style: {
      touchAction: "none",
      left: `${ROW_HEADER_WIDTH}px`,
      top: `${COL_HEADER_HEIGHT}px`,
      width: `${layout.width + freeze.width}px`,
      height: `${layout.height + freeze.height}px`,
      ...(surfaceController.surfaceCursor
        ? { cursor: surfaceController.surfaceCursor }
        : {}),
    },
  };
}
