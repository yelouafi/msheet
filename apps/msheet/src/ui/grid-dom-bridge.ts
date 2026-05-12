import type {
  ClipboardEvent as ReactClipboardEvent,
  CSSProperties,
  HTMLAttributes,
  KeyboardEvent as ReactKeyboardEvent,
  RefObject,
  UIEvent as ReactUIEvent,
  WheelEvent as ReactWheelEvent,
} from "react";
import {
  isGridRootApplyScrollCommand,
  type GridRootScrollCommand,
  type GridRootVirtualScrollController,
  type GridRootWheelDeltaMode,
  type GridRootElementHostModel,
  type GridSurfaceElementHostModel,
  type GridViewportSizeSnapshot,
} from "./spreadsheet-ui-renderer";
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
    | "onWheel"
  >
  & {
    "data-testid": string;
    className: string;
    ref: RefObject<HTMLDivElement | null>;
    tabIndex: number;
  };

export interface GridRootElementPropsInput {
  gridRef: RefObject<HTMLDivElement | null>;
  host: GridRootElementHostModel;
  keyboardClipboardHandlers: GridRootKeyboardClipboardHandlers;
  rootElementListeners: readonly GridRootElementListener[];
  scrollController: GridRootScrollController;
  virtualScrollController: GridRootVirtualScrollController;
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
  host: GridSurfaceElementHostModel;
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
  host,
  keyboardClipboardHandlers,
  rootElementListeners,
  scrollController,
  virtualScrollController,
}: GridRootElementPropsInput): GridRootElementProps {
  const rootScrollController = createGridRootScrollSyncElementController({
    scrollController,
    virtualScrollController,
  });
  const rootWheelController = createGridRootWheelElementController({
    scrollController,
    virtualScrollController,
  });

  return {
    ref: gridRef,
    "data-testid": host.testId,
    className: host.className,
    tabIndex: host.tabIndex,
    onKeyDown: keyboardClipboardHandlers.onKeyDown,
    onCopy: keyboardClipboardHandlers.onCopy,
    onCut: keyboardClipboardHandlers.onCut,
    onPaste: keyboardClipboardHandlers.onPaste,
    ...getGridRootElementListenerProps(rootElementListeners),
    onScroll: rootScrollController.onScroll,
    onWheel: rootWheelController.onWheel,
  };
}

interface GridRootWheelElementControllerInput {
  scrollController: GridRootScrollController;
  virtualScrollController: GridRootVirtualScrollController;
}

function createGridRootWheelElementController({
  scrollController,
  virtualScrollController,
}: GridRootWheelElementControllerInput) {
  const rootScrollCommandController =
    createGridRootScrollCommandElementController({
      scrollController,
    });

  return {
    onWheel: (event: ReactWheelEvent<HTMLDivElement>) => {
      const wheel = {
        deltaMode: getGridRootWheelDeltaMode(event.deltaMode),
        deltaX: event.deltaX,
        deltaY: event.deltaY,
        shiftKey: event.shiftKey,
      };
      const command = virtualScrollController.resolveWheelScrollCommand({
        wheel,
      });
      event.preventDefault();
      if (!isGridRootApplyScrollCommand(command)) {
        return;
      }

      rootScrollCommandController.applyScrollCommand(
        event.currentTarget,
        command,
      );
    },
  };
}

interface GridRootScrollSyncElementControllerInput {
  scrollController: GridRootScrollController;
  virtualScrollController: GridRootVirtualScrollController;
}

function createGridRootScrollSyncElementController({
  scrollController,
  virtualScrollController,
}: GridRootScrollSyncElementControllerInput) {
  const rootScrollCommandController =
    createGridRootScrollCommandElementController({
      scrollController,
    });

  return {
    onScroll: (event: ReactUIEvent<HTMLDivElement>) => {
      const command = virtualScrollController.resolveHostScrollCommand({
        scroll: {
          scrollLeft: event.currentTarget.scrollLeft,
          scrollTop: event.currentTarget.scrollTop,
        },
      });

      rootScrollCommandController.applyScrollCommand(
        event.currentTarget,
        command,
      );
    },
  };
}

interface GridRootScrollCommandElementControllerInput {
  scrollController: GridRootScrollController;
}

function createGridRootScrollCommandElementController({
  scrollController,
}: GridRootScrollCommandElementControllerInput) {
  return {
    applyScrollCommand: (
      host: GridRootScrollCommandElementHost,
      command: GridRootScrollCommand,
    ) => applyGridRootScrollElementCommand({
      command,
      host,
      scrollController,
    }),
  };
}

export interface GridRootScrollCommandElementHost {
  scrollLeft: number;
  scrollTop: number;
}

export interface ApplyGridRootScrollElementCommandInput {
  command: GridRootScrollCommand;
  host: GridRootScrollCommandElementHost;
  scrollController: GridRootScrollController;
}

export function applyGridRootScrollElementCommand({
  command,
  host,
  scrollController,
}: ApplyGridRootScrollElementCommandInput) {
  if (!isGridRootApplyScrollCommand(command)) return;

  host.scrollLeft = command.scroll.scrollLeft;
  host.scrollTop = command.scroll.scrollTop;
  scrollController.onScroll(command.scroll);
}

function getGridRootWheelDeltaMode(deltaMode: number): GridRootWheelDeltaMode {
  switch (deltaMode) {
    case 1:
      return "line";
    case 2:
      return "page";
    default:
      return "pixel";
  }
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
  host,
  surfaceController,
}: GridSurfaceElementPropsInput): GridSurfaceElementProps {
  return {
    "data-testid": host.testId,
    className: host.className,
    onPointerDown: surfaceController.onPointerDown,
    onPointerLeave: surfaceController.onPointerLeave,
    onPointerMove: surfaceController.onPointerMove,
    onDoubleClick: surfaceController.onDoubleClick,
    onContextMenu: surfaceController.onContextMenu,
    style: host.style,
  };
}
