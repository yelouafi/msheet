import { describe, expect, it } from "vitest";
import type { RectBounds } from "@msheet/core/bounds";
import type { SelectionState } from "@msheet/core/types";
import { buildGridLayoutMetrics } from "@msheet/grid-layout";
import {
  createGridRuntime,
  type GridRuntimeSurfaceController,
} from "../grid-runtime";
import type { GridCanvasSurface } from "../canvas";
import {
  createGridRendererInput,
  type GridRendererCellSource,
} from "../grid-renderer-input";
import type {
  CanvasCellSourceReadModel,
} from "../sheet-canvas-cell-model";
import { buildGridRenderTransaction } from "../transaction";

const chrome = {
  columnHeaderHeight: 24,
  rowHeaderWidth: 50,
};
const selection: SelectionState = {
  activeCell: { row: 0, col: 0 },
  ranges: [{
    start: { row: 0, col: 0 },
    end: { row: 0, col: 0 },
  }],
};
const emptyRendererCellSource: GridRendererCellSource<CanvasCellSourceReadModel, null> = {
  reader: {
    createReadContext: () => null,
    getCellReadModel: (row, col) => ({
      bounds: createBounds(row, col, row, col),
      cell: undefined,
      isActive: false,
      isEditing: false,
      isSelected: false,
    }),
    getCellReadModels: () => [],
  },
  resolveDisplayText: () => "",
  resolveTextAlign: () => "left",
  resolveTextClipRect: ({ rect }) => rect,
  resolveTextColorOverride: () => null,
};

describe("grid runtime", () => {
  it("tracks host handles and updates the renderer runtime model", () => {
    const runtime = createGridRuntime<
      { kind: "root" },
      TestCanvasSurface,
      { kind: "overlay" }
    >();
    const rootElement = { kind: "root" } as const;
    const canvasElement = createTestCanvasSurface();
    const overlayHostElement = { kind: "overlay" } as const;

    runtime.mount({
      canvasElement,
      overlayHostElement,
      rootElement,
    });

    expect(runtime.getSnapshot()).toMatchObject({
      canvasElement,
      overlayHostElement,
      rootElement,
      status: "mounted",
    });

    const rendererModel = runtime.update({
      getGrid: () => null,
      input: createRendererInput(),
      paintCacheKey: "font-v1",
    });

    expect(runtime.getRendererModel()).toBe(rendererModel);
    expect(rendererModel.viewportCanvasModel.paintCacheKey).toBe("font-v1");
    expect(runtime.repaint()).toBe(true);
  });

  it("schedules runtime-owned paints", () => {
    const callbacks: (() => void)[] = [];
    let cancelCount = 0;
    const runtime = createGridRuntime<
      { kind: "root" },
      TestCanvasSurface,
      { kind: "overlay" }
    >({
      scheduleRepaint: (callback) => {
        callbacks.push(callback);
        return () => {
          cancelCount += 1;
        };
      },
    });

    runtime.mount({
      canvasElement: createTestCanvasSurface(),
      rootElement: { kind: "root" },
    });

    expect(callbacks).toHaveLength(0);

    runtime.update({
      getGrid: () => null,
      input: createRendererInput(),
      paintCacheKey: "font-v1",
    });
    runtime.update({
      getGrid: () => null,
      input: createRendererInput(),
      paintCacheKey: "font-v2",
    });

    expect(callbacks).toHaveLength(1);

    callbacks[0]!();
    runtime.update({
      getGrid: () => null,
      input: createRendererInput(),
      paintCacheKey: "font-v3",
    });

    expect(callbacks).toHaveLength(2);

    runtime.dispose();
    expect(cancelCount).toBe(1);
  });

  it("binds canvas surface events and cursor through the runtime", () => {
    const runtime = createGridRuntime<
      { kind: "root" },
      TestCanvasSurface,
      { kind: "overlay" },
      TestPointerEvent,
      TestMouseEvent,
      TestPointerEvent
    >();
    const canvasElement = createTestCanvasSurface();
    const pointerEvents: TestPointerEvent[] = [];
    const mouseEvents: TestMouseEvent[] = [];

    runtime.mount({
      canvasElement,
      rootElement: { kind: "root" },
    });
    runtime.attachSurfaceController(createTestSurfaceController({
      mouseEvents,
      pointerEvents,
      surfaceCursor: "crosshair",
    }));

    expect(canvasElement.style.cursor).toBe("crosshair");

    const pointerEvent = { kind: "pointer-event" } as const;
    const mouseEvent = { kind: "mouse-event" } as const;

    canvasElement.dispatch("pointerdown", pointerEvent);
    canvasElement.dispatch("pointermove", pointerEvent);
    canvasElement.dispatch("dblclick", mouseEvent);
    canvasElement.dispatch("contextmenu", mouseEvent);

    expect(pointerEvents).toEqual([pointerEvent, pointerEvent]);
    expect(mouseEvents).toEqual([mouseEvent, mouseEvent]);

    const nextPointerEvents: TestPointerEvent[] = [];
    runtime.attachSurfaceController(createTestSurfaceController({
      pointerEvents: nextPointerEvents,
      surfaceCursor: null,
    }));

    expect(canvasElement.style.cursor).toBe("");

    canvasElement.dispatch("pointerdown", pointerEvent);
    expect(pointerEvents).toHaveLength(2);
    expect(nextPointerEvents).toEqual([pointerEvent]);

    runtime.dispose();
    canvasElement.dispatch("pointerdown", pointerEvent);
    expect(nextPointerEvents).toHaveLength(1);
  });

  it("clears handles on dispose and rejects further updates", () => {
    const runtime = createGridRuntime();

    runtime.mount({
      canvasElement: createTestCanvasSurface(),
      rootElement: {},
    });
    runtime.dispose();

    expect(runtime.getSnapshot()).toEqual({
      canvasElement: null,
      overlayHostElement: null,
      rendererModel: null,
      rootElement: null,
      status: "disposed",
    });
    expect(() => runtime.update({
      getGrid: () => null,
      input: createRendererInput(),
    })).toThrow("Cannot use a disposed grid runtime");
  });
});

interface TestCanvasSurface extends GridCanvasSurface {
  addEventListener: (
    type: TestCanvasEventType,
    listener: TestCanvasEventListener,
  ) => void;
  dispatch: (type: TestCanvasEventType, event: unknown) => void;
  kind: "canvas";
  removeEventListener: (
    type: TestCanvasEventType,
    listener: TestCanvasEventListener,
  ) => void;
  style: {
    cursor: string;
  };
}

type TestCanvasEventListener = (event: unknown) => void;
type TestCanvasEventType =
  | "contextmenu"
  | "dblclick"
  | "pointerdown"
  | "pointerleave"
  | "pointermove";
type TestMouseEvent = { kind: "mouse-event" };
type TestPointerEvent = { kind: "pointer-event" };

function createTestCanvasSurface(): TestCanvasSurface {
  const listeners = new Map<TestCanvasEventType, Set<TestCanvasEventListener>>();

  return {
    addEventListener: (type, listener) => {
      const eventListeners = listeners.get(type) ?? new Set();
      eventListeners.add(listener);
      listeners.set(type, eventListeners);
    },
    dispatch: (type, event) => {
      for (const listener of listeners.get(type) ?? []) {
        listener(event);
      }
    },
    height: 0,
    kind: "canvas",
    removeEventListener: (type, listener) => {
      listeners.get(type)?.delete(listener);
    },
    style: {
      cursor: "",
    },
    width: 0,
    getContext: () => null,
  };
}

function createTestSurfaceController({
  mouseEvents = [],
  pointerEvents = [],
  surfaceCursor,
}: {
  mouseEvents?: TestMouseEvent[];
  pointerEvents?: TestPointerEvent[];
  surfaceCursor: string | null;
}): GridRuntimeSurfaceController<
  TestPointerEvent,
  TestMouseEvent,
  TestPointerEvent
> {
  return {
    onContextMenu: (event) => {
      mouseEvents.push(event);
    },
    onDoubleClick: (event) => {
      mouseEvents.push(event);
    },
    onPointerDown: (event) => {
      pointerEvents.push(event);
    },
    onPointerLeave: (event) => {
      pointerEvents.push(event);
    },
    onPointerMove: (event) => {
      pointerEvents.push(event);
    },
    onWindowPointerCancel: () => undefined,
    onWindowPointerMove: () => undefined,
    onWindowPointerUp: () => undefined,
    surfaceCursor,
  };
}

function createRendererInput() {
  const layout = buildGridLayoutMetrics({
    cols: 4,
    defaultColumnWidth: 100,
    defaultRowHeight: 24,
    rows: 4,
  });
  const renderTransaction = buildGridRenderTransaction({
    chrome,
    layout,
    viewport: {
      height: 160,
      scrollLeft: 0,
      scrollTop: 0,
      width: 260,
    },
  });

  return createGridRendererInput({
    borderOverlayKeys: {
      borderEdgesKey: "{}",
      filteredRowsKey: "{}",
      hiddenColumnsKey: "{}",
      hiddenRowsKey: "{}",
      mergesKey: "{}",
    },
    cells: {
      cellSource: emptyRendererCellSource,
    },
    clipboard: {
      activeSheetId: "sheet-1",
      clipboard: null,
      clipboardMode: null,
      showClipboardOverlay: false,
    },
    fill: {
      editingCell: null,
      selection,
      spillAnchor: null,
    },
    fillPreview: null,
    freeze: renderTransaction.freeze,
    gridWindow: {
      renderTransaction,
      visibleWindow: renderTransaction.cellPanes[0]!.window,
    },
    headers: {
      ranges: selection.ranges,
    },
    layout,
    referenceHighlights: {
      activeSheetName: "Sheet1",
      editingSheetName: "Sheet1",
      formulaRefs: [],
    },
    tables: {
      activeCell: selection.activeCell,
      activeSheetId: "sheet-1",
      editingCell: null,
      tables: [],
    },
    tableResizePreview: null,
  });
}

function createBounds(
  top: number,
  left: number,
  bottom: number,
  right: number,
): RectBounds {
  return {
    topLeft: { row: top, col: left },
    bottomRight: { row: bottom, col: right },
  };
}
