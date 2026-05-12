import { describe, expect, it, vi } from "vitest";
import {
  createGridRootInteractionController,
  type GridRootHeaderController,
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
  it("delegates root and window events to header and drag controllers", () => {
    const header = createHeaderController();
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
    const controller = createGridRootInteractionController<
      MouseEventModel,
      WindowMouseEventModel,
      KeyboardEventModel
    >({
      getHeaderController: () => header,
      getWindowDragControllers: () => [dragA, dragB],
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
    ]);
  });

  it("allows missing header and partial drag controllers", () => {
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
      getHeaderController: () => null,
      getWindowDragControllers: () => [dragController],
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

    expect(dragController.onWindowMouseMove).toHaveBeenCalledWith(
      windowMouseEvent,
    );
  });
});
