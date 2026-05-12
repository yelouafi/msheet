import { describe, expect, it, vi } from "vitest";
import {
  createGridRootInteractionController,
  createGridRootInteractionSystem,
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
  it("creates a root interaction system from controllers and window drags", () => {
    const header = createHeaderController();
    const surface = createSurfaceController();
    const windowDragControllers = [createDragController()];

    expect(
      createGridRootInteractionSystem({
        header,
        surface,
        windowDragControllers,
      }),
    ).toEqual({
      header,
      surface,
      windowDragControllers,
    });
  });

  it("delegates root and window events to header and drag controllers", () => {
    const header = createHeaderController();
    const surface = createSurfaceController();
    const dragA = createDragController();
    const dragB = createDragController();
    const windowDispatchOrder: string[] = [];
    header.onWindowMouseMove = vi.fn(() =>
      windowDispatchOrder.push("header:mousemove"),
    );
    dragA.onWindowMouseMove = vi.fn(() =>
      windowDispatchOrder.push("drag-a:mousemove"),
    );
    dragB.onWindowMouseMove = vi.fn(() =>
      windowDispatchOrder.push("drag-b:mousemove"),
    );
    header.onWindowMouseUp = vi.fn(() =>
      windowDispatchOrder.push("header:mouseup"),
    );
    dragA.onWindowMouseUp = vi.fn(() =>
      windowDispatchOrder.push("drag-a:mouseup"),
    );
    dragB.onWindowMouseUp = vi.fn(() =>
      windowDispatchOrder.push("drag-b:mouseup"),
    );
    header.onWindowBlur = vi.fn(() => windowDispatchOrder.push("header:blur"));
    dragA.onWindowBlur = vi.fn(() => windowDispatchOrder.push("drag-a:blur"));
    dragB.onWindowBlur = vi.fn(() => windowDispatchOrder.push("drag-b:blur"));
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
        header,
        surface,
        windowDragControllers: [dragA, dragB],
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

    expect(dragA.onWindowMouseMove).toHaveBeenCalledWith(windowMouseEvent);
    expect(dragB.onWindowMouseMove).toHaveBeenCalledWith(windowMouseEvent);
    expect(dragA.onWindowMouseUp).toHaveBeenCalledWith(windowMouseEvent);
    expect(dragB.onWindowMouseUp).toHaveBeenCalledWith(windowMouseEvent);
    expect(dragA.onWindowKeyDown).toHaveBeenCalledWith(keyboardEvent);
    expect(dragB.onWindowKeyDown).toHaveBeenCalledWith(keyboardEvent);
    expect(dragA.onWindowBlur).toHaveBeenCalledTimes(1);
    expect(dragB.onWindowBlur).toHaveBeenCalledTimes(1);
    expect(surface.onWindowBlur).toHaveBeenCalledTimes(1);
    expect(windowDispatchOrder).toEqual([
      "header:mousemove",
      "drag-a:mousemove",
      "drag-b:mousemove",
      "header:mouseup",
      "drag-a:mouseup",
      "drag-b:mouseup",
      "header:blur",
      "drag-a:blur",
      "drag-b:blur",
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
        windowDragControllers: [],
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
