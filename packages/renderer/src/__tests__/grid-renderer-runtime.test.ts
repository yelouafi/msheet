import { describe, expect, it } from "vitest";
import type { RectBounds } from "@msheet/core/bounds";
import type { SelectionState } from "@msheet/core/types";
import { buildGridLayoutMetrics } from "@msheet/grid-layout";
import { createGridRendererInput } from "../grid-renderer-input";
import type { GridRendererCellSource } from "../grid-renderer-input";
import { createGridRendererRuntimeModel } from "../grid-renderer-runtime";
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

describe("grid renderer runtime", () => {
  it("creates the post-input render and interaction model bundle", () => {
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
    const visibleWindow = renderTransaction.cellPanes[0]!.window;
    const rendererInput = createGridRendererInput({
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
        visibleWindow,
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
    const grid = {
      getBoundingClientRect: () => ({
        left: 10,
        top: 20,
      }),
      scrollLeft: 0,
      scrollTop: 0,
    };
    const runtime = createGridRendererRuntimeModel({
      getGrid: () => grid,
      input: rendererInput,
      paintCacheKey: "font-v1",
    });

    expect(runtime.frameModels.frameModel).toBe(runtime.frameModel);
    expect(runtime.frameModels.interactionFrameModel).toBe(
      runtime.interactionFrameModel,
    );
    expect(runtime.frameModel.renderTransaction).toBe(renderTransaction);
    expect(runtime.gridRootHostModel.root.testId).toBe("grid-root");
    expect(runtime.gridRootHostModel.interactionLayer.style.width).toBe(
      `${layout.width}px`,
    );
    expect(runtime.viewportCanvasModel.frameModel).toBe(runtime.frameModel);
    expect(runtime.viewportCanvasModel.paintCacheKey).toBe("font-v1");
    expect(runtime.surfaceResolverModel.getCellFromPoint(
      10 + chrome.rowHeaderWidth + 12,
      20 + chrome.columnHeaderHeight + 10,
    )).toEqual({ row: 0, col: 0 });
    expect(
      runtime.surfaceResolverModel.interactionResolver.getColumnHeaderFromPoint(
        10 + chrome.rowHeaderWidth + 12,
      ),
    ).toBe(0);
  });
});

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
