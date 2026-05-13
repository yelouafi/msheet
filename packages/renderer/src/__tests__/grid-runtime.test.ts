import { describe, expect, it } from "vitest";
import type { RectBounds } from "@msheet/core/bounds";
import type { SelectionState } from "@msheet/core/types";
import { buildGridLayoutMetrics } from "@msheet/grid-layout";
import {
  createGridRuntime,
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
  kind: "canvas";
}

function createTestCanvasSurface(): TestCanvasSurface {
  return {
    height: 0,
    kind: "canvas",
    width: 0,
    getContext: () => null,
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
