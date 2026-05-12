import { describe, expect, it, vi } from "vitest";
import {
  createGridRootElementListeners,
  createGridRootGlobalListeners,
  createGridRootInteractionController,
  createGridRootScrollElementController,
  createGridRootScrollController,
  createGridRootInteractionSystem,
  createGridRootSurfaceElementController,
  getGridRootWindowDragControllers,
  type GridRootHeaderController,
  type GridRootSurfaceController,
  type GridRootWindowDragController,
} from "../grid-root-interaction-controller";

interface MouseEventModel {
  kind: "mouse";
}

interface WindowMouseEventModel {
  kind: "window-mouse";
}

interface KeyboardEventModel {
  key: string;
}

interface PointerEventModel {
  kind: "pointer";
}

interface SurfaceMouseEventModel {
  kind: "surface-mouse";
}

interface WindowPointerEventModel {
  kind: "window-pointer";
}

interface ScrollEventModel {
  currentTarget: {
    scrollLeft: number;
    scrollTop: number;
  };
}

function createHeaderController(): GridRootHeaderController<
  MouseEventModel,
  WindowMouseEventModel
> {
  return {
    onContextMenu: vi.fn(),
    onDoubleClick: vi.fn(),
    onMouseDown: vi.fn(),
    onMouseLeave: vi.fn(),
    onMouseMove: vi.fn(),
    onWindowBlur: vi.fn(),
    onWindowMouseMove: vi.fn(),
    onWindowMouseUp: vi.fn(),
  };
}

function createSurfaceController(): GridRootSurfaceController<
  PointerEventModel,
  SurfaceMouseEventModel,
  WindowPointerEventModel
> {
  return {
    onContextMenu: vi.fn(),
    onDoubleClick: vi.fn(),
    onPointerDown: vi.fn(),
    onPointerLeave: vi.fn(),
    onPointerMove: vi.fn(),
    onWindowBlur: vi.fn(),
    onWindowPointerCancel: vi.fn(),
    onWindowPointerMove: vi.fn(),
    onWindowPointerUp: vi.fn(),
    surfaceCursor: "crosshair",
  };
}

function createDragController(): GridRootWindowDragController<
  WindowMouseEventModel,
  KeyboardEventModel
> {
  return {
    onWindowBlur: vi.fn(),
    onWindowKeyDown: vi.fn(),
    onWindowMouseMove: vi.fn(),
    onWindowMouseUp: vi.fn(),
  };
}

describe("grid root interaction controller", () => {
  it("creates a root interaction system from named controllers and window drags", () => {
    const header = createHeaderController();
    const surface = createSurfaceController();
    const autofill = createDragController();
    const resize = createDragController();
    const tableResize = createDragController();

    expect(
      createGridRootInteractionSystem({
        autofillDragController: autofill,
        header,
        resizeDragController: resize,
        surface,
        tableResizeDragController: tableResize,
      }),
    ).toEqual({
      header,
      surface,
      windowDragControllers: {
        autofill,
        resize,
        tableResize,
      },
    });
  });

  it("orders named window drag controllers through the renderer registry", () => {
    const autofill = createDragController();
    const resize = createDragController();
    const tableResize = createDragController();

    expect(
      getGridRootWindowDragControllers({
        autofill,
        resize,
        tableResize,
      }),
    ).toEqual([resize, tableResize, autofill]);
  });

  it("creates a root scroll controller for viewport scroll updates", () => {
    const onViewportScroll = vi.fn();
    const controller = createGridRootScrollController({
      onViewportScroll,
    });
    const snapshot = {
      scrollLeft: 120,
      scrollTop: 48,
    };

    controller.onScroll(snapshot);

    expect(onViewportScroll).toHaveBeenCalledWith(snapshot);
  });

  it("creates a root scroll element controller from scroll host events", () => {
    const onViewportScroll = vi.fn();
    const scrollController = createGridRootScrollController({
      onViewportScroll,
    });
    const elementController = createGridRootScrollElementController<
      ScrollEventModel
    >({
      getScrollHost: (event) => event.currentTarget,
      scrollController,
    });

    elementController.onScroll({
      currentTarget: {
        scrollLeft: 96,
        scrollTop: 240,
      },
    });

    expect(onViewportScroll).toHaveBeenCalledWith({
      scrollLeft: 96,
      scrollTop: 240,
    });
  });

  it("describes root element listeners in renderer-owned prop order", () => {
    const controller = createGridRootInteractionController<
      MouseEventModel,
      WindowMouseEventModel,
      KeyboardEventModel,
      PointerEventModel,
      SurfaceMouseEventModel,
      WindowPointerEventModel
    >({
      getInteractionSystem: () => null,
    });
    const listeners = createGridRootElementListeners(controller);

    expect(listeners.map(({ type }) => type)).toEqual([
      "mousedown",
      "mousemove",
      "mouseleave",
      "dblclick",
      "contextmenu",
    ]);
    expect(listeners[0]?.handler).toBe(controller.onMouseDown);
    expect(listeners[1]?.handler).toBe(controller.onMouseMove);
    expect(listeners[2]?.handler).toBe(controller.onMouseLeave);
    expect(listeners[3]?.handler).toBe(controller.onDoubleClick);
    expect(listeners[4]?.handler).toBe(controller.onContextMenu);
  });

  it("describes root global listeners in renderer-owned attachment order", () => {
    const controller = createGridRootInteractionController<
      MouseEventModel,
      WindowMouseEventModel,
      KeyboardEventModel,
      PointerEventModel,
      SurfaceMouseEventModel,
      WindowPointerEventModel
    >({
      getInteractionSystem: () => null,
    });
    const listeners = createGridRootGlobalListeners(controller);

    expect(listeners.map(({ target, type }) => `${target}:${type}`)).toEqual([
      "document:mousemove",
      "document:mouseup",
      "document:keydown",
      "document:pointermove",
      "document:pointerup",
      "document:pointercancel",
      "window:blur",
    ]);
    expect(listeners[0]?.handler).toBe(controller.onWindowMouseMove);
    expect(listeners[1]?.handler).toBe(controller.onWindowMouseUp);
    expect(listeners[2]?.handler).toBe(controller.onWindowKeyDown);
    expect(listeners[3]?.handler).toBe(
      controller.surface.onWindowPointerMove,
    );
    expect(listeners[4]?.handler).toBe(controller.surface.onWindowPointerUp);
    expect(listeners[5]?.handler).toBe(
      controller.surface.onWindowPointerCancel,
    );
    expect(listeners[6]?.handler).toBe(controller.onWindowBlur);
  });

  it("creates the surface-facing controller from the root controller", () => {
    const controller = createGridRootInteractionController<
      MouseEventModel,
      WindowMouseEventModel,
      KeyboardEventModel,
      PointerEventModel,
      SurfaceMouseEventModel,
      WindowPointerEventModel
    >({
      getInteractionSystem: () => null,
    });
    const surfaceController = createGridRootSurfaceElementController({
      controller,
      surfaceCursor: "crosshair",
    });

    expect(surfaceController.onContextMenu).toBe(
      controller.surface.onContextMenu,
    );
    expect(surfaceController.onDoubleClick).toBe(
      controller.surface.onDoubleClick,
    );
    expect(surfaceController.onPointerDown).toBe(
      controller.surface.onPointerDown,
    );
    expect(surfaceController.onPointerLeave).toBe(
      controller.surface.onPointerLeave,
    );
    expect(surfaceController.onPointerMove).toBe(
      controller.surface.onPointerMove,
    );
    expect(surfaceController.onWindowPointerCancel).toBe(
      controller.surface.onWindowPointerCancel,
    );
    expect(surfaceController.onWindowPointerMove).toBe(
      controller.surface.onWindowPointerMove,
    );
    expect(surfaceController.onWindowPointerUp).toBe(
      controller.surface.onWindowPointerUp,
    );
    expect(surfaceController.surfaceCursor).toBe("crosshair");
  });

  it("delegates root and window events to header and drag controllers", () => {
    const header = createHeaderController();
    const surface = createSurfaceController();
    const autofillDrag = createDragController();
    const resizeDrag = createDragController();
    const tableResizeDrag = createDragController();
    const windowDispatchOrder: string[] = [];
    header.onWindowMouseMove = vi.fn(() =>
      windowDispatchOrder.push("header:mousemove"),
    );
    autofillDrag.onWindowMouseMove = vi.fn(() =>
      windowDispatchOrder.push("autofill:mousemove"),
    );
    resizeDrag.onWindowMouseMove = vi.fn(() =>
      windowDispatchOrder.push("resize:mousemove"),
    );
    tableResizeDrag.onWindowMouseMove = vi.fn(() =>
      windowDispatchOrder.push("table-resize:mousemove"),
    );
    header.onWindowMouseUp = vi.fn(() =>
      windowDispatchOrder.push("header:mouseup"),
    );
    autofillDrag.onWindowMouseUp = vi.fn(() =>
      windowDispatchOrder.push("autofill:mouseup"),
    );
    resizeDrag.onWindowMouseUp = vi.fn(() =>
      windowDispatchOrder.push("resize:mouseup"),
    );
    tableResizeDrag.onWindowMouseUp = vi.fn(() =>
      windowDispatchOrder.push("table-resize:mouseup"),
    );
    header.onWindowBlur = vi.fn(() => windowDispatchOrder.push("header:blur"));
    autofillDrag.onWindowBlur = vi.fn(() =>
      windowDispatchOrder.push("autofill:blur"),
    );
    resizeDrag.onWindowBlur = vi.fn(() =>
      windowDispatchOrder.push("resize:blur"),
    );
    tableResizeDrag.onWindowBlur = vi.fn(() =>
      windowDispatchOrder.push("table-resize:blur"),
    );
    surface.onWindowBlur = vi.fn(() => windowDispatchOrder.push("surface:blur"));
    const controller = createGridRootInteractionController<
      MouseEventModel,
      WindowMouseEventModel,
      KeyboardEventModel,
      PointerEventModel,
      SurfaceMouseEventModel,
      WindowPointerEventModel
    >({
      getInteractionSystem: () => createGridRootInteractionSystem({
        autofillDragController: autofillDrag,
        header,
        resizeDragController: resizeDrag,
        surface,
        tableResizeDragController: tableResizeDrag,
      }),
    });
    const mouseEvent: MouseEventModel = { kind: "mouse" };
    const windowMouseEvent: WindowMouseEventModel = { kind: "window-mouse" };
    const keyboardEvent: KeyboardEventModel = { key: "Escape" };

    controller.onMouseDown(mouseEvent);
    controller.onMouseMove(mouseEvent);
    controller.onMouseLeave(mouseEvent);
    controller.onDoubleClick(mouseEvent);
    controller.onContextMenu(mouseEvent);
    controller.onWindowMouseMove(windowMouseEvent);
    controller.onWindowMouseUp(windowMouseEvent);
    controller.onWindowKeyDown(keyboardEvent);
    controller.onWindowBlur();

    expect(header.onMouseDown).toHaveBeenCalledWith(mouseEvent);
    expect(header.onMouseMove).toHaveBeenCalledWith(mouseEvent);
    expect(header.onMouseLeave).toHaveBeenCalledTimes(1);
    expect(header.onDoubleClick).toHaveBeenCalledWith(mouseEvent);
    expect(header.onContextMenu).toHaveBeenCalledWith(mouseEvent);
    expect(header.onWindowMouseMove).toHaveBeenCalledWith(windowMouseEvent);
    expect(header.onWindowMouseUp).toHaveBeenCalledTimes(1);
    expect(header.onWindowBlur).toHaveBeenCalledTimes(1);

    expect(resizeDrag.onWindowMouseMove).toHaveBeenCalledWith(windowMouseEvent);
    expect(tableResizeDrag.onWindowMouseMove).toHaveBeenCalledWith(
      windowMouseEvent,
    );
    expect(autofillDrag.onWindowMouseMove).toHaveBeenCalledWith(
      windowMouseEvent,
    );
    expect(resizeDrag.onWindowMouseUp).toHaveBeenCalledWith(windowMouseEvent);
    expect(tableResizeDrag.onWindowMouseUp).toHaveBeenCalledWith(
      windowMouseEvent,
    );
    expect(autofillDrag.onWindowMouseUp).toHaveBeenCalledWith(windowMouseEvent);
    expect(resizeDrag.onWindowKeyDown).toHaveBeenCalledWith(keyboardEvent);
    expect(tableResizeDrag.onWindowKeyDown).toHaveBeenCalledWith(keyboardEvent);
    expect(autofillDrag.onWindowKeyDown).toHaveBeenCalledWith(keyboardEvent);
    expect(resizeDrag.onWindowBlur).toHaveBeenCalledTimes(1);
    expect(tableResizeDrag.onWindowBlur).toHaveBeenCalledTimes(1);
    expect(autofillDrag.onWindowBlur).toHaveBeenCalledTimes(1);
    expect(surface.onWindowBlur).toHaveBeenCalledTimes(1);
    expect(windowDispatchOrder).toEqual([
      "header:mousemove",
      "resize:mousemove",
      "table-resize:mousemove",
      "autofill:mousemove",
      "header:mouseup",
      "resize:mouseup",
      "table-resize:mouseup",
      "autofill:mouseup",
      "header:blur",
      "resize:blur",
      "table-resize:blur",
      "autofill:blur",
      "surface:blur",
    ]);
  });

  it("delegates surface events and window pointer events to the surface controller", () => {
    const header = createHeaderController();
    const surface = createSurfaceController();
    const controller = createGridRootInteractionController<
      MouseEventModel,
      WindowMouseEventModel,
      KeyboardEventModel,
      PointerEventModel,
      SurfaceMouseEventModel,
      WindowPointerEventModel
    >({
      getInteractionSystem: () => createGridRootInteractionSystem({
        header,
        surface,
      }),
    });
    const pointerEvent: PointerEventModel = { kind: "pointer" };
    const surfaceMouseEvent: SurfaceMouseEventModel = { kind: "surface-mouse" };
    const windowPointerEvent: WindowPointerEventModel = {
      kind: "window-pointer",
    };

    controller.surface.onPointerDown(pointerEvent);
    controller.surface.onPointerMove(pointerEvent);
    controller.surface.onPointerLeave(pointerEvent);
    controller.surface.onDoubleClick(surfaceMouseEvent);
    controller.surface.onContextMenu(surfaceMouseEvent);
    controller.surface.onWindowPointerMove(windowPointerEvent);
    controller.surface.onWindowPointerUp(windowPointerEvent);
    controller.surface.onWindowPointerCancel(windowPointerEvent);

    expect(surface.onPointerDown).toHaveBeenCalledWith(pointerEvent);
    expect(surface.onPointerMove).toHaveBeenCalledWith(pointerEvent);
    expect(surface.onPointerLeave).toHaveBeenCalledTimes(1);
    expect(surface.onDoubleClick).toHaveBeenCalledWith(surfaceMouseEvent);
    expect(surface.onContextMenu).toHaveBeenCalledWith(surfaceMouseEvent);
    expect(surface.onWindowPointerMove).toHaveBeenCalledWith(windowPointerEvent);
    expect(surface.onWindowPointerUp).toHaveBeenCalledWith(windowPointerEvent);
    expect(surface.onWindowPointerCancel).toHaveBeenCalledWith(
      windowPointerEvent,
    );
  });

  it("allows a missing interaction system", () => {
    const dragController = {
      onWindowMouseMove: vi.fn(),
    } satisfies GridRootWindowDragController<
      WindowMouseEventModel,
      KeyboardEventModel
    >;
    const controller = createGridRootInteractionController<
      MouseEventModel,
      WindowMouseEventModel,
      KeyboardEventModel
    >({
      getInteractionSystem: () => null,
    });
    const mouseEvent: MouseEventModel = { kind: "mouse" };
    const windowMouseEvent: WindowMouseEventModel = { kind: "window-mouse" };

    controller.onMouseDown(mouseEvent);
    controller.onMouseMove(mouseEvent);
    controller.onMouseLeave(mouseEvent);
    controller.onDoubleClick(mouseEvent);
    controller.onContextMenu(mouseEvent);
    controller.onWindowMouseMove(windowMouseEvent);
    controller.onWindowMouseUp(windowMouseEvent);
    controller.onWindowKeyDown({ key: "Escape" });
    controller.onWindowBlur();
    controller.surface.onPointerDown(mouseEvent);

    expect(dragController.onWindowMouseMove).not.toHaveBeenCalled();
  });
});
