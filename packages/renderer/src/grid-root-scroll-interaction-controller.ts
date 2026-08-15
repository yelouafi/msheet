import {
  hitTestGridRootScrollbar,
  type GridRootScrollbarAxis,
} from "./grid-root-scrollbar-model";
import {
  isGridRootApplyScrollCommand,
  type GridRootScrollCommand,
} from "./grid-root-scroll-command";
import type {
  GridRootScrollController,
} from "./grid-root-interaction-controller";
import type {
  GridRootVirtualScrollController,
} from "./grid-root-virtual-scroll-controller";
import type {
  GridRootWheelDeltaMode,
} from "./grid-root-wheel-scroll-controller";

export interface GridRootScrollInteractionController {
  onPointerDownCapture: (
    event: GridRootScrollbarPointerDownEvent,
  ) => void;
  onWheel: (event: GridRootWheelInteractionEvent) => void;
  onWindowPointerCancel: (
    event: GridRootScrollbarWindowPointerEvent,
  ) => void;
  onWindowPointerMove: (
    event: GridRootScrollbarWindowPointerEvent,
  ) => void;
  onWindowPointerUp: (
    event: GridRootScrollbarWindowPointerEvent,
  ) => void;
}

export interface GridRootScrollInteractionControllerInput {
  onScrollActivity?: () => void;
  scrollbarActive?: boolean | GridRootScrollbarActiveProvider;
  scrollController: GridRootScrollController;
  virtualScrollController: GridRootVirtualScrollController;
}

export type GridRootScrollbarActiveProvider = () => boolean;

export interface GridRootWheelInteractionEvent {
  clientX?: number;
  clientY?: number;
  deltaMode: number;
  deltaX: number;
  deltaY: number;
  preventDefault: () => void;
  shiftKey: boolean;
}

export interface GridRootScrollbarPointerHost {
  getBoundingClientRect: () => GridRootScrollbarPointerHostRect;
}

export interface GridRootScrollbarPointerHostRect {
  left: number;
  top: number;
}

export interface GridRootScrollbarPointerEvent {
  clientX: number;
  clientY: number;
  pointerId: number;
  preventDefault: () => void;
}

export interface GridRootScrollbarPointerDownEvent
  extends GridRootScrollbarPointerEvent {
  button: number;
  currentTarget?: GridRootScrollbarPointerHost | null;
  isPrimary: boolean;
  stopPropagation: () => void;
}

export type GridRootScrollbarWindowPointerEvent =
  GridRootScrollbarPointerEvent;

interface GridRootScrollbarPointerDragState {
  axis: GridRootScrollbarAxis;
  pointerId: number;
  startClientX: number;
  startClientY: number;
  startScroll: ReturnType<GridRootVirtualScrollController["getCurrentScroll"]>;
}

export interface ApplyGridRootScrollCommandInput {
  command: GridRootScrollCommand;
  scrollController: GridRootScrollController;
}

export function applyGridRootScrollCommand({
  command,
  scrollController,
}: ApplyGridRootScrollCommandInput) {
  if (!isGridRootApplyScrollCommand(command)) return;

  scrollController.onScroll(command.scroll);
}

export function createGridRootScrollInteractionController({
  onScrollActivity,
  scrollbarActive = true,
  scrollController,
  virtualScrollController,
}: GridRootScrollInteractionControllerInput): GridRootScrollInteractionController {
  let dragState: GridRootScrollbarPointerDragState | null = null;

  const applyScrollCommand = (command: GridRootScrollCommand) => {
    applyGridRootScrollCommand({
      command,
      scrollController,
    });
  };
  const stopDrag = () => {
    dragState = null;
  };
  const handleWindowPointerUp = (
    event: GridRootScrollbarWindowPointerEvent,
  ) => {
    if (!dragState || event.pointerId !== dragState.pointerId) return;

    event.preventDefault();
    stopDrag();
  };

  return {
    onPointerDownCapture: (event) => {
      if (event.button !== 0 || !event.isPrimary) return;
      if (!resolveGridRootScrollbarActive(scrollbarActive)) return;

      const point = getGridRootScrollbarPointerPoint(event);
      if (!point) return;

      const hit = hitTestGridRootScrollbar({
        point,
        scrollbarModel: virtualScrollController.getScrollbarModel(),
      });
      if (!hit || hit.part !== "thumb") return;

      dragState = {
        axis: hit.axis,
        pointerId: event.pointerId,
        startClientX: event.clientX,
        startClientY: event.clientY,
        startScroll: virtualScrollController.getCurrentScroll(),
      };
      onScrollActivity?.();
      event.preventDefault();
      event.stopPropagation();
    },
    onWheel: (event) => {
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

      onScrollActivity?.();
      applyScrollCommand(command);
    },
    onWindowPointerCancel: handleWindowPointerUp,
    onWindowPointerMove: (event) => {
      if (!dragState || event.pointerId !== dragState.pointerId) return;

      const dragDelta = dragState.axis === "horizontal"
        ? event.clientX - dragState.startClientX
        : event.clientY - dragState.startClientY;
      const command = virtualScrollController.resolveScrollbarThumbDragCommand({
        axis: dragState.axis,
        dragDelta,
        startScroll: dragState.startScroll,
      });

      event.preventDefault();
      onScrollActivity?.();
      applyScrollCommand(command);
    },
    onWindowPointerUp: handleWindowPointerUp,
  };
}

function resolveGridRootScrollbarActive(
  scrollbarActive: boolean | GridRootScrollbarActiveProvider,
): boolean {
  return typeof scrollbarActive === "function"
    ? scrollbarActive()
    : scrollbarActive;
}

function getGridRootScrollbarPointerPoint(
  event: GridRootScrollbarPointerDownEvent,
) {
  const host = event.currentTarget;
  if (!host || typeof host.getBoundingClientRect !== "function") return null;

  const rect = host.getBoundingClientRect();
  return {
    x: event.clientX - rect.left,
    y: event.clientY - rect.top,
  };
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
