import { describe, expect, it, vi } from "vitest";
import {
  createGridSurfaceBodyController,
  type GridSurfaceBodyMouseEvent,
} from "../grid-surface-body-controller";

const selection = {
  activeCell: { row: 1, col: 0 },
  ranges: [{ start: { row: 1, col: 0 }, end: { row: 1, col: 4 } }],
};

function createMouseEvent(
  overrides: Partial<GridSurfaceBodyMouseEvent> = {},
): GridSurfaceBodyMouseEvent {
  return {
    clientX: 10,
    clientY: 20,
    preventDefault: vi.fn(),
    ...overrides,
  };
}

describe("grid surface body controller", () => {
  it("routes double clicks to cell actions", () => {
    const closeContextMenu = vi.fn();
    const doubleClickCell = vi.fn();
    const controller = createGridSurfaceBodyController({
      actions: {
        closeContextMenu,
        doubleClickCell,
        focusGrid: vi.fn(),
        openContextMenu: vi.fn(),
        prepareContextMenu: vi.fn(() => true),
      },
      cols: 5,
      getCellFromPoint: () => ({ row: 2, col: 3 }),
      rows: 5,
      selection,
    });

    controller.onDoubleClick(createMouseEvent());

    expect(closeContextMenu).toHaveBeenCalledTimes(1);
    expect(doubleClickCell).toHaveBeenCalledWith({ row: 2, col: 3 });
  });

  it("prevents suppressed double clicks before cell lookup", () => {
    const event = createMouseEvent();
    const getCellFromPoint = vi.fn(() => ({ row: 2, col: 3 }));
    const doubleClickCell = vi.fn();
    const controller = createGridSurfaceBodyController({
      actions: {
        closeContextMenu: vi.fn(),
        doubleClickCell,
        focusGrid: vi.fn(),
        openContextMenu: vi.fn(),
        prepareContextMenu: vi.fn(() => true),
        shouldSuppressDoubleClick: () => true,
      },
      cols: 5,
      getCellFromPoint,
      rows: 5,
      selection,
    });

    controller.onDoubleClick(event);

    expect(event.preventDefault).toHaveBeenCalledTimes(1);
    expect(getCellFromPoint).not.toHaveBeenCalled();
    expect(doubleClickCell).not.toHaveBeenCalled();
  });

  it("routes context menu targets through app preparation and open actions", () => {
    const event = createMouseEvent({ clientX: 24, clientY: 36 });
    const focusGrid = vi.fn();
    const openContextMenu = vi.fn();
    const prepareContextMenu = vi.fn(() => true);
    const controller = createGridSurfaceBodyController({
      actions: {
        closeContextMenu: vi.fn(),
        doubleClickCell: vi.fn(),
        focusGrid,
        openContextMenu,
        prepareContextMenu,
      },
      cols: 5,
      getCellFromPoint: () => ({ row: 1, col: 2 }),
      rows: 5,
      selection,
    });

    controller.onContextMenu(event);

    expect(prepareContextMenu).toHaveBeenCalledWith({
      coord: { row: 1, col: 2 },
      kind: "row",
      selected: true,
    });
    expect(event.preventDefault).toHaveBeenCalledTimes(1);
    expect(focusGrid).toHaveBeenCalledTimes(1);
    expect(openContextMenu).toHaveBeenCalledWith({
      kind: "row",
      x: 24,
      y: 36,
    });
  });

  it("skips context menu open when no target or preparation rejects it", () => {
    const openContextMenu = vi.fn();
    const first = createGridSurfaceBodyController({
      actions: {
        closeContextMenu: vi.fn(),
        doubleClickCell: vi.fn(),
        focusGrid: vi.fn(),
        openContextMenu,
        prepareContextMenu: vi.fn(() => true),
      },
      cols: 5,
      getCellFromPoint: () => null,
      rows: 5,
      selection,
    });
    const second = createGridSurfaceBodyController({
      actions: {
        closeContextMenu: vi.fn(),
        doubleClickCell: vi.fn(),
        focusGrid: vi.fn(),
        openContextMenu,
        prepareContextMenu: vi.fn(() => false),
      },
      cols: 5,
      getCellFromPoint: () => ({ row: 1, col: 2 }),
      rows: 5,
      selection,
    });

    first.onContextMenu(createMouseEvent());
    second.onContextMenu(createMouseEvent());

    expect(openContextMenu).not.toHaveBeenCalled();
  });
});
