import { describe, expect, it } from "vitest";
import type { RectBounds } from "@msheet/core/bounds";
import type { SelectionState } from "@msheet/core/types";
import {
  buildGridLayoutMetrics,
  type GridWindow,
} from "@msheet/grid-layout";
import {
  createGridFrameSnapshot,
  createGridFrameSnapshotFromSections,
  createGridFrameSnapshotSourceFromSections,
  type GridFrameSnapshotSource,
} from "../grid-frame-snapshot";
import { createGridFrameModelsFromRendererInput } from "../grid-frame-models";
import type {
  CanvasCellSourceProvider,
  CanvasCellSourceReadModel,
} from "../sheet-canvas-cell-model";
import {
  createGridRendererInput,
  type GridRendererCellSource,
} from "../grid-renderer-input";
import {
  buildGridRenderTransaction,
  type GridRenderTransaction,
} from "../transaction";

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
const emptyCellSourceProvider: CanvasCellSourceProvider<{ bounds: RectBounds }> = {
  createSource: () => null,
  getReadModels: () => [],
};
const emptyRendererCellSource: GridRendererCellSource<CanvasCellSourceReadModel, null> = {
  cacheScope: {},
  renderKey: "empty",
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

describe("grid frame snapshot", () => {
  it("assembles pane cells, table regions, and overlay command groups from a renderer source", () => {
    const layout = createLayout();
    const renderTransaction = createTransaction(layout);
    const source = createSource();

    const snapshot = createGridFrameSnapshot({
      freeze: renderTransaction.freeze,
      layout,
      renderTransaction,
      source,
      visibleWindow: getVisibleWindow(renderTransaction),
    });

    expect(snapshot.headerSelection).toBe(source.headerSelection);
    expect(snapshot.layout).toBe(layout);
    expect(snapshot.renderTransaction).toBe(renderTransaction);
    expect(snapshot.cellPanes.map((entry) => entry.pane.id)).toEqual(["body"]);
    expect(snapshot.cellPanes[0]?.cells).toEqual([]);
    expect(snapshot.tableRegions).toEqual([]);
    expect(snapshot.overlayCommandGroups).toHaveLength(6);
    expect(snapshot.overlayCommandGroups[1]?.length).toBeGreaterThan(0);
    expect(snapshot.overlayCommandGroups[3]?.length).toBeGreaterThan(0);
  });

  it("suppresses selection visuals while a cell editor is active", () => {
    const layout = createLayout();
    const renderTransaction = createTransaction(layout);
    const source = createSource({
      fillModel: {
        editingCell: { row: 0, col: 0 },
        selection,
        spillAnchor: null,
      },
    });

    const snapshot = createGridFrameSnapshot({
      freeze: renderTransaction.freeze,
      layout,
      renderTransaction,
      source,
      visibleWindow: getVisibleWindow(renderTransaction),
    });

    expect(snapshot.overlayCommandGroups[3]).toEqual([]);
  });

  it("maps frame source sections into the renderer source shape", () => {
    const source = createSource();

    const mappedSource = createGridFrameSnapshotSourceFromSections({
      cells: {
        cellSourceProvider: source.cellSourceProvider,
      },
      headers: {
        headerSelection: source.headerSelection,
      },
      overlays: {
        borderOverlayKeys: source.borderOverlayKeys,
        clipboardModel: source.clipboardModel,
        fillModel: source.fillModel,
        refHighlightModel: source.refHighlightModel,
      },
      tables: {
        tableModel: source.tableModel,
      },
    });

    expect(mappedSource).toEqual(source);
  });

  it("creates a frame snapshot directly from source sections", () => {
    const layout = createLayout();
    const renderTransaction = createTransaction(layout);
    const source = createSource();

    const snapshot = createGridFrameSnapshotFromSections({
      cells: {
        cellSourceProvider: source.cellSourceProvider,
      },
      freeze: renderTransaction.freeze,
      headers: {
        headerSelection: source.headerSelection,
      },
      layout,
      overlays: {
        borderOverlayKeys: source.borderOverlayKeys,
        clipboardModel: source.clipboardModel,
        fillModel: source.fillModel,
        refHighlightModel: source.refHighlightModel,
      },
      renderTransaction,
      tables: {
        tableModel: source.tableModel,
      },
      visibleWindow: getVisibleWindow(renderTransaction),
    });

    expect(snapshot.headerSelection).toBe(source.headerSelection);
    expect(snapshot.renderTransaction).toBe(renderTransaction);
    expect(snapshot.overlayCommandGroups).toHaveLength(6);
  });

  it("resolves fill preview bounds when creating a frame snapshot from sections", () => {
    const layout = createLayout();
    const renderTransaction = createTransaction(layout);
    const source = createSource();

    const snapshot = createGridFrameSnapshotFromSections({
      cells: {
        cellSourceProvider: source.cellSourceProvider,
      },
      fillPreview: {
        expanded: createBounds(0, 0, 2, 0),
      },
      freeze: renderTransaction.freeze,
      headers: {
        headerSelection: source.headerSelection,
      },
      layout,
      overlays: {
        borderOverlayKeys: source.borderOverlayKeys,
        clipboardModel: source.clipboardModel,
        fillModel: source.fillModel,
        refHighlightModel: source.refHighlightModel,
      },
      renderTransaction,
      tables: {
        tableModel: source.tableModel,
      },
      visibleWindow: getVisibleWindow(renderTransaction),
    });

    expect(snapshot.overlayCommandGroups[3]?.some((item) =>
      item.command.kind === "fillRect" &&
      item.command.color === "rgba(26, 115, 232, 0.06)"
    )).toBe(true);
  });

  it("creates visual and interaction frame models from a renderer input", () => {
    const layout = createLayout();
    const renderTransaction = createTransaction(layout);
    const source = createSource();

    const rendererInput = createGridRendererInput({
      borderOverlayKeys: source.borderOverlayKeys,
      cells: {
        cellSource: emptyRendererCellSource,
      },
      clipboard: source.clipboardModel,
      fill: source.fillModel,
      fillPreview: null,
      freeze: renderTransaction.freeze,
      headers: source.headerSelection,
      gridWindow: {
        renderTransaction,
        visibleWindow: getVisibleWindow(renderTransaction),
      },
      layout,
      referenceHighlights: source.refHighlightModel,
      tables: source.tableModel,
      tableResizePreview: null,
    });
    const models = createGridFrameModelsFromRendererInput(rendererInput);

    expect(models.frameModel.renderTransaction).toBe(renderTransaction);
    expect(models.interactionFrameModel.renderTransaction).toBe(renderTransaction);
    expect(models.frameModel.layout).toBe(models.interactionFrameModel.layout);
  });
});

function createLayout() {
  return buildGridLayoutMetrics({
    cols: 6,
    rows: 6,
    defaultColumnWidth: 100,
    defaultRowHeight: 24,
  });
}

function createTransaction(layout: ReturnType<typeof createLayout>): GridRenderTransaction {
  return buildGridRenderTransaction({
    chrome,
    layout,
    viewport: {
      height: 160,
      scrollLeft: 0,
      scrollTop: 0,
      width: 260,
    },
  });
}

function createSource(
  overrides: Partial<GridFrameSnapshotSource<{ bounds: RectBounds }>> = {},
): GridFrameSnapshotSource<{ bounds: RectBounds }> {
  const activeCell = { row: 0, col: 0 };

  return {
    borderOverlayKeys: {
      borderEdgesKey: "{}",
      filteredRowsKey: "{}",
      hiddenColumnsKey: "{}",
      hiddenRowsKey: "{}",
      mergesKey: "{}",
    },
    cellSourceProvider: emptyCellSourceProvider,
    clipboardModel: {
      activeSheetId: "sheet-1",
      clipboard: {
        bounds: {
          topLeft: activeCell,
          bottomRight: activeCell,
        },
        sourceSheetId: "sheet-1",
      },
      clipboardMode: "copy",
      showClipboardOverlay: true,
    },
    fillModel: {
      editingCell: null,
      selection,
      spillAnchor: null,
    },
    headerSelection: {
      ranges: selection.ranges,
    },
    refHighlightModel: {
      activeSheetName: "Sheet1",
      editingSheetName: "Sheet1",
      formulaRefs: [],
    },
    tableModel: {
      activeCell,
      activeSheetId: "sheet-1",
      editingCell: null,
      tables: [],
    },
    ...overrides,
  };
}

function createBounds(top: number, left: number, bottom: number, right: number): RectBounds {
  return {
    topLeft: { row: top, col: left },
    bottomRight: { row: bottom, col: right },
  };
}

function getVisibleWindow(renderTransaction: GridRenderTransaction): GridWindow {
  const bodyPane = renderTransaction.cellPanes.find((pane) => pane.id === "body");
  if (!bodyPane) throw new Error("Expected body pane");
  return bodyPane.window;
}
