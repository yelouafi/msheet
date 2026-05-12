import { describe, expect, it, vi } from "vitest";
import {
  createGridSurfaceTableSelectionController,
  type GridSurfaceTableSelectionMouseEvent,
  type GridSurfaceTableSelectionPointerEvent,
} from "../grid-surface-table-selection-controller";
import type { GridSurfaceInteractionResolver } from "../grid-surface-interaction-resolver";
import type { TableSelectionHit } from "../table-selection-hit-testing";

const tableHit: TableSelectionHit = {
  bounds: {
    bottomRight: { row: 3, col: 3 },
    topLeft: { row: 1, col: 1 },
  },
  includeHeaders: true,
  kind: "table",
  tableId: "table-1",
};

const selection = {
  activeCell: { row: 0, col: 0 },
  ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
};

function createResolver(hit: TableSelectionHit | null): GridSurfaceInteractionResolver {
  return {
    getBodyOverlayHit: vi.fn(() => null),
    getCellFromPoint: vi.fn(() => null),
    getColumnHeaderFromPoint: vi.fn(() => null),
    getHeaderHit: vi.fn(() => null),
    getRowHeaderFromPoint: vi.fn(() => null),
    getSheetPointFromPoint: vi.fn(() => null),
    getTableSelectionHit: vi.fn(() => hit),
  };
}

function createMouseEvent(
  overrides: Partial<GridSurfaceTableSelectionMouseEvent> = {},
): GridSurfaceTableSelectionMouseEvent {
  return {
    clientX: 10,
    clientY: 20,
    ...overrides,
  };
}

function createPointerEvent(
  overrides: Partial<GridSurfaceTableSelectionPointerEvent> = {},
): GridSurfaceTableSelectionPointerEvent {
  return {
    button: 0,
    buttons: 0,
    clientX: 10,
    clientY: 20,
    ctrlKey: false,
    detail: 1,
    isPrimary: true,
    metaKey: false,
    pointerType: "mouse",
    preventDefault: vi.fn(),
    ...overrides,
  };
}

describe("grid surface table selection controller", () => {
  it("classifies table selection events outside formula mode", () => {
    const controller = createGridSurfaceTableSelectionController({
      actions: {
        selectTableRange: vi.fn(),
        setCursor: vi.fn(),
      },
      getFormulaMode: () => false,
      getInteractionResolver: () => createResolver(tableHit),
      getSelection: () => selection,
    });

    expect(controller.isTableSelectionEvent(createMouseEvent())).toBe(true);
  });

  it("updates and clears the table selection cursor", () => {
    const setCursor = vi.fn();
    const controller = createGridSurfaceTableSelectionController({
      actions: {
        selectTableRange: vi.fn(),
        setCursor,
      },
      getFormulaMode: () => false,
      getInteractionResolver: () => createResolver(tableHit),
      getSelection: () => selection,
    });

    controller.onPointerMove(createPointerEvent({ buttons: 0 }));
    controller.onPointerMove(createPointerEvent({ buttons: 1 }));
    controller.onPointerLeave();

    expect(setCursor).toHaveBeenCalledTimes(2);
    expect(setCursor).toHaveBeenNthCalledWith(1, "cell");
    expect(setCursor).toHaveBeenNthCalledWith(2, null);
  });

  it("selects table ranges from primary pointer down events", () => {
    const selectTableRange = vi.fn();
    const setCursor = vi.fn();
    const event = createPointerEvent({ ctrlKey: true });
    const controller = createGridSurfaceTableSelectionController({
      actions: {
        selectTableRange,
        setCursor,
      },
      getFormulaMode: () => false,
      getInteractionResolver: () => createResolver(tableHit),
      getSelection: () => selection,
    });

    expect(controller.onPointerDown(event)).toBe(true);
    expect(event.preventDefault).toHaveBeenCalledTimes(1);
    expect(selectTableRange).toHaveBeenCalledWith({
      cursor: "cell",
      hit: tableHit,
      kind: "select-table-range",
    }, true);
    expect(setCursor).toHaveBeenCalledWith("cell");
  });

  it("ignores formula mode, non-primary, secondary mouse, and empty table selection hits", () => {
    const selectTableRange = vi.fn();
    const actions = {
      selectTableRange,
      setCursor: vi.fn(),
    };

    expect(createGridSurfaceTableSelectionController({
      actions,
      getFormulaMode: () => true,
      getInteractionResolver: () => createResolver(tableHit),
      getSelection: () => selection,
    }).isTableSelectionEvent(createMouseEvent())).toBe(false);
    expect(createGridSurfaceTableSelectionController({
      actions,
      getFormulaMode: () => false,
      getInteractionResolver: () => createResolver(tableHit),
      getSelection: () => selection,
    }).onPointerDown(createPointerEvent({ isPrimary: false }))).toBe(false);
    expect(createGridSurfaceTableSelectionController({
      actions,
      getFormulaMode: () => false,
      getInteractionResolver: () => createResolver(tableHit),
      getSelection: () => selection,
    }).onPointerDown(createPointerEvent({ button: 2 }))).toBe(false);
    expect(createGridSurfaceTableSelectionController({
      actions,
      getFormulaMode: () => false,
      getInteractionResolver: () => createResolver(null),
      getSelection: () => selection,
    }).onPointerDown(createPointerEvent())).toBe(false);

    expect(selectTableRange).not.toHaveBeenCalled();
  });
});
