import { describe, expect, it, vi } from "vitest";
import {
  applyGridRootScrollCommand,
  createGridRootScrollInteractionController,
} from "../grid-root-scroll-interaction-controller";
import {
  createGridRootScrollModel,
} from "../grid-root-scroll-model";
import {
  createGridRootVirtualScrollController,
} from "../grid-root-virtual-scroll-controller";

describe("grid root scroll interaction controller", () => {
  it("applies renderer scroll commands to the root scroll controller", () => {
    const scrollController = createTestScrollController();

    applyGridRootScrollCommand({
      command: {
        scroll: {
          scrollLeft: 48,
          scrollTop: 96,
        },
        type: "apply-scroll",
      },
      scrollController,
    });

    expect(scrollController.onScroll).toHaveBeenCalledWith({
      scrollLeft: 48,
      scrollTop: 96,
    });
  });

  it("ignores empty renderer scroll commands", () => {
    const scrollController = createTestScrollController();

    applyGridRootScrollCommand({
      command: {
        type: "none",
      },
      scrollController,
    });

    expect(scrollController.onScroll).not.toHaveBeenCalled();
  });

  it("resolves wheel events through the virtual scroll controller", () => {
    const scrollController = createTestScrollController();
    const activity = vi.fn();
    let currentScroll = {
      scrollLeft: 0,
      scrollTop: 0,
    };
    scrollController.onScroll.mockImplementation((scroll) => {
      currentScroll = scroll;
    });
    const controller = createGridRootScrollInteractionController({
      onScrollActivity: activity,
      scrollController,
      virtualScrollController: createTestVirtualScrollController({
        getCurrentScroll: () => currentScroll,
      }),
    });
    const event = createTestWheelEvent({
      deltaY: 40,
    });

    controller.onWheel(event);

    expect(event.preventDefault).toHaveBeenCalledTimes(1);
    expect(activity).toHaveBeenCalledTimes(1);
    expect(scrollController.onScroll).toHaveBeenCalledWith({
      scrollLeft: 0,
      scrollTop: 40,
    });
  });

  it("drags renderer-owned scrollbar thumbs from root pointer events", () => {
    const scrollController = createTestScrollController();
    const activity = vi.fn();
    const controller = createGridRootScrollInteractionController({
      onScrollActivity: activity,
      scrollController,
      virtualScrollController: createTestVirtualScrollController(),
    });
    const pointerDownEvent = createTestPointerEvent({
      clientX: 195,
      clientY: 5,
      currentTarget: {
        getBoundingClientRect: () => ({
          left: 0,
          top: 0,
        }),
      },
    });

    controller.onPointerDownCapture(pointerDownEvent);
    controller.onWindowPointerMove(createTestPointerEvent({
      clientX: 195,
      clientY: 25,
    }));
    controller.onWindowPointerUp(createTestPointerEvent({
      clientX: 195,
      clientY: 25,
    }));

    expect(pointerDownEvent.preventDefault).toHaveBeenCalledTimes(1);
    expect(pointerDownEvent.stopPropagation).toHaveBeenCalledTimes(1);
    expect(activity).toHaveBeenCalledTimes(2);
    expect(scrollController.onScroll).toHaveBeenCalledTimes(1);
    expect(scrollController.onScroll.mock.calls[0]?.[0].scrollTop).toBeGreaterThan(
      0,
    );
  });

  it("checks scrollbar activity through a live provider", () => {
    const scrollController = createTestScrollController();
    let scrollbarActive = false;
    const controller = createGridRootScrollInteractionController({
      scrollbarActive: () => scrollbarActive,
      scrollController,
      virtualScrollController: createTestVirtualScrollController(),
    });
    const pointerDownEvent = createTestPointerEvent({
      clientX: 195,
      clientY: 5,
      currentTarget: {
        getBoundingClientRect: () => ({
          left: 0,
          top: 0,
        }),
      },
    });

    controller.onPointerDownCapture(pointerDownEvent);
    expect(pointerDownEvent.preventDefault).not.toHaveBeenCalled();

    scrollbarActive = true;
    controller.onPointerDownCapture(pointerDownEvent);

    expect(pointerDownEvent.preventDefault).toHaveBeenCalledTimes(1);
  });
});

function createTestScrollController() {
  return {
    onScroll: vi.fn<(scroll: {
      scrollLeft: number;
      scrollTop: number;
    }) => void>(),
  };
}

function createTestVirtualScrollController({
  getCurrentScroll = () => ({
    scrollLeft: 0,
    scrollTop: 0,
  }),
}: {
  getCurrentScroll?: () => {
    scrollLeft: number;
    scrollTop: number;
  };
} = {}) {
  return createGridRootVirtualScrollController({
    chrome: {
      columnHeaderHeight: 0,
      rowHeaderWidth: 0,
    },
    freeze: {
      height: 0,
      width: 0,
    },
    getCurrentScroll,
    getScrollModel: () =>
      createGridRootScrollModel({
        contentSize: {
          height: 1000,
          width: 1000,
        },
        viewportSize: {
          height: 200,
          width: 200,
        },
      }),
  });
}

function createTestWheelEvent({
  deltaMode = 0,
  deltaX = 0,
  deltaY = 0,
  shiftKey = false,
}: {
  deltaMode?: number;
  deltaX?: number;
  deltaY?: number;
  shiftKey?: boolean;
}) {
  return {
    deltaMode,
    deltaX,
    deltaY,
    preventDefault: vi.fn(),
    shiftKey,
  };
}

function createTestPointerEvent({
  button = 0,
  clientX,
  clientY,
  currentTarget,
  isPrimary = true,
  pointerId = 1,
}: {
  button?: number;
  clientX: number;
  clientY: number;
  currentTarget?: {
    getBoundingClientRect: () => {
      left: number;
      top: number;
    };
  };
  isPrimary?: boolean;
  pointerId?: number;
}) {
  return {
    button,
    clientX,
    clientY,
    currentTarget,
    isPrimary,
    pointerId,
    preventDefault: vi.fn(),
    stopPropagation: vi.fn(),
  };
}
