import { describe, expect, it } from "vitest";
import {
  createGridRendererCellSource,
  type GridRendererCellsSource,
} from "../grid-renderer-cell-source";
import { gridRenderController } from "../grid-render-controller";
import { buildGridLayoutMetrics } from "../spreadsheet-ui-layout";
import {
  createGridRendererInput,
  type GridRendererInputHeaders,
  type GridRendererInputOverlays,
  type GridRendererInputTables,
} from "../spreadsheet-ui-renderer";
import type {
  CellData,
  CellReadContext,
  CellReadModel,
  RectBounds,
  SelectionState,
} from "../spreadsheet-ui-session";

const selection: SelectionState = {
  activeCell: { row: 0, col: 0 },
  ranges: [{
    start: { row: 0, col: 0 },
    end: { row: 0, col: 0 },
  }],
};

describe("grid renderer cell source", () => {
  it("lets renderer create the canvas cell provider from app cell semantics", () => {
    const layout = buildGridLayoutMetrics({
      cols: 4,
      rows: 4,
      defaultColumnWidth: 100,
      defaultRowHeight: 24,
    });
    const renderTransaction = gridRenderController.buildRenderTransaction({
      chrome: {
        columnHeaderHeight: 24,
        rowHeaderWidth: 50,
      },
      layout,
      viewport: {
        height: 120,
        scrollLeft: 0,
        scrollTop: 0,
        width: 180,
      },
    });
    const cell = createCell("Hello");
    const readModel = createReadModel(cell);
    const readContext = {} as CellReadContext;
    const getReadModelsCalls: unknown[] = [];
    const cells: GridRendererCellsSource = {
      displaySettings: {
        dateOrderPreference: "browser",
        decimalSeparator: "",
        functionLanguage: "",
        locale: "en-US",
        thousandsSeparator: "",
      },
      reader: {
        createReadContext: () => readContext,
        getCellReadModel: (row, col) => createReadModel(undefined, row, col),
        getCellReadModels: (requestedBounds, options) => {
          getReadModelsCalls.push({ bounds: requestedBounds, options });
          return [readModel];
        },
      },
      renderKey: "cells-v1",
    };
    const overlays = createOverlays();
    const headers: GridRendererInputHeaders = {
      ranges: selection.ranges,
    };
    const tables: GridRendererInputTables = {
      activeCell: selection.activeCell,
      activeSheetId: "sheet-1",
      editingCell: null,
      tables: [],
    };
    const spreadsheetClipboard = {
      cells: {},
      bounds: createCellBounds(0, 0),
      sourceSheetId: "sheet-1",
    };
    const input = createGridRendererInput({
      borderOverlayKeys: overlays.borderOverlayKeys,
      cells: {
        cellSource: createGridRendererCellSource(layout, cells),
      },
      clipboard: {
        activeSheetId: "sheet-1",
        clipboard: spreadsheetClipboard,
        clipboardMode: "copy",
        showClipboardOverlay: true,
      },
      fill: overlays.fill,
      fillPreview: null,
      freeze: renderTransaction.freeze,
      gridWindow: {
        renderTransaction,
        visibleWindow: getVisibleWindow(renderTransaction),
      },
      headers,
      layout,
      referenceHighlights: overlays.referenceHighlights,
      tables,
      tableResizePreview: null,
    });

    const { frameModel } =
      gridRenderController.createFrameModelsFromRendererInput(input);

    expect(input.overlays.clipboard.clipboard).toEqual({
      bounds: spreadsheetClipboard.bounds,
      sourceSheetId: spreadsheetClipboard.sourceSheetId,
    });
    expect(frameModel.headerSelection).toBe(headers);
    expect(frameModel.renderTransaction).toBe(renderTransaction);
    expect(frameModel.cellPanes[0]?.cells).toHaveLength(1);
    expect(getReadModelsCalls).toEqual([{
      bounds: expect.any(Object),
      options: {
        context: readContext,
      },
    }]);
    expect(frameModel.cellPanes[0]?.cells[0]?.displayValue).toBe("Hello");
    expect(frameModel.cellPanes[0]?.cells[0]?.textAlign).toBe("left");
    expect(frameModel.cellPanes[0]?.cells[0]?.textColor).toBe("#ff0000");
  });
});

function createOverlays(): GridRendererInputOverlays {
  return {
    borderOverlayKeys: {
      borderEdgesKey: "{}",
      filteredRowsKey: "{}",
      hiddenColumnsKey: "{}",
      hiddenRowsKey: "{}",
      mergesKey: "{}",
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
    referenceHighlights: {
      activeSheetName: "Sheet1",
      editingSheetName: "Sheet1",
      formulaRefs: [],
    },
  };
}

function createCell(value: string): CellData {
  return {
    input: value,
    value,
    format: {
      textColor: "#ff0000",
    },
  };
}

function createReadModel(
  cell: CellData | undefined,
  row = 0,
  col = 0,
): CellReadModel {
  return {
    anchor: { row, col },
    bounds: createCellBounds(row, col),
    cell,
    coord: { row, col },
    isActive: row === 0 && col === 0,
    isAnchor: true,
    isCovered: false,
    isEditing: false,
    isMerged: false,
    isSelected: row === 0 && col === 0,
  };
}

function createCellBounds(row: number, col: number): RectBounds {
  return {
    topLeft: { row, col },
    bottomRight: { row, col },
  };
}

function getVisibleWindow(renderTransaction: ReturnType<typeof gridRenderController.buildRenderTransaction>) {
  const bodyPane = renderTransaction.cellPanes.find((pane) => pane.id === "body");
  if (!bodyPane) throw new Error("Expected body pane");
  return bodyPane.window;
}
