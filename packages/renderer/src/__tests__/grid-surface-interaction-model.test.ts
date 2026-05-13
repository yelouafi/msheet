import { describe, expect, it, vi } from "vitest";
import {
  createGridSurfaceInteractionInput,
  createGridSurfaceRootInteractionSystem,
} from "../grid-surface-interaction-model";
import type { GridRootInteractionControllers } from "../grid-root-interaction-system";
import type { GridRendererInput } from "../grid-renderer-input";
import type { GridSurfaceInteractionResolver } from "../grid-surface-interaction-resolver";
import type { CanvasCellSourceReadModel } from "../sheet-canvas-cell-model";

type TestMouseEvent = { kind: "mouse" };
type TestPointerEvent = { kind: "pointer" };

describe("grid surface interaction model", () => {
  it("builds surface interaction input from renderer input selection", () => {
    const selection = {
      activeCell: { row: 1, col: 2 },
      ranges: [{
        start: { row: 1, col: 2 },
        end: { row: 3, col: 4 },
      }],
    };
    const getCellFromPoint = vi.fn();
    const interactionResolver = {} as GridSurfaceInteractionResolver;
    const startFillDrag = vi.fn(() => true);
    const startTableResizeDrag = vi.fn(() => false);

    const input = createGridSurfaceInteractionInput({
      cols: 10,
      getCellFromPoint,
      interactionResolver,
      rendererInput: {
        overlays: {
          fill: {
            editingCell: null,
            selection,
            spillAnchor: null,
          },
        },
      } as Pick<GridRendererInput<CanvasCellSourceReadModel, null>, "overlays">,
      rows: 20,
      startFillDrag,
      startTableResizeDrag,
    });

    expect(input).toEqual({
      cols: 10,
      getCellFromPoint,
      interactionResolver,
      rows: 20,
      selection,
      startFillDrag,
      startTableResizeDrag,
    });
  });

  it("composes root interaction system drag lanes", () => {
    const controllers = {
      header: { onMouseDown: vi.fn() },
      surface: { onPointerDown: vi.fn(), surfaceCursor: "cell" },
    } as unknown as GridRootInteractionControllers<
      TestMouseEvent,
      TestMouseEvent,
      TestPointerEvent,
      TestMouseEvent,
      TestPointerEvent
    >;
    const autofillDragController = { onWindowMouseMove: vi.fn() };
    const resizeDragController = { onWindowMouseUp: vi.fn() };
    const tableResizeDragController = { onWindowBlur: vi.fn() };

    const system = createGridSurfaceRootInteractionSystem({
      autofillDragController,
      interactionControllers: controllers,
      resizeDragController,
      tableResizeDragController,
    });

    expect(system.header).toBe(controllers.header);
    expect(system.surface).toBe(controllers.surface);
    expect(system.windowDragControllers).toEqual({
      autofill: autofillDragController,
      resize: resizeDragController,
      tableResize: tableResizeDragController,
    });
  });
});
