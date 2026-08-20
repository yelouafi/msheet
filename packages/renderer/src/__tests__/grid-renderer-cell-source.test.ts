import { describe, expect, it } from "vitest";
import { buildGridLayoutMetrics } from "@msheet/grid-layout";
import type {
  CellData,
  SelectionState,
} from "@msheet/core/types";
import type { RectBounds } from "@msheet/core/bounds";
import {
  createGridRendererCellSource,
} from "../grid-renderer-cell-source";
import {
  createGridRendererInput,
  type GridRendererInputHeaders,
  type GridRendererInputOverlays,
  type GridRendererInputTables,
} from "../grid-renderer-input";
import type {
  GridRendererSessionCellsSource,
} from "../grid-renderer-session";
import {
  buildGridRenderTransaction,
} from "../transaction";
import {
  createGridFrameModelsFromRendererInput,
} from "../grid-frame-models";
import type {
  CanvasCellSourceReadModel,
} from "../sheet-canvas-cell-model";
import { getCanvasCellTextDecorations } from "../sheet-canvas-cell-style";
import { DEFAULT_HYPERLINK_TEXT_COLOR } from "../hyperlink-style";

const selection: SelectionState = {
  activeCell: { row: 0, col: 0 },
  ranges: [{
    start: { row: 0, col: 0 },
    end: { row: 0, col: 0 },
  }],
};

describe("grid renderer cell source", () => {
  it("lets renderer create the canvas cell provider from session cell semantics", () => {
    const layout = buildGridLayoutMetrics({
      cols: 4,
      rows: 4,
      defaultColumnWidth: 100,
      defaultRowHeight: 24,
    });
    const renderTransaction = buildGridRenderTransaction({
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
    const readContext = {};
    const getReadModelsCalls: unknown[] = [];
    const cells: GridRendererSessionCellsSource<
      CanvasCellSourceReadModel,
      typeof readContext
    > = {
      reader: {
        createReadContext: () => readContext,
        getCellReadModel: (row, col) => createReadModel(undefined, row, col),
        getCellReadModels: (requestedBounds, options) => {
          getReadModelsCalls.push({ bounds: requestedBounds, options });
          return [readModel];
        },
      },
      renderKey: "cells-v1",
      resolveCellDisplay: (sourceCell) => ({
        text: String(sourceCell?.value ?? sourceCell?.input ?? ""),
      }),
      resolveCellTextAlign: () => "left",
      resolveCellTextColor: (sourceCell) => sourceCell?.format?.textColor ?? "",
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

    const { frameModel } = createGridFrameModelsFromRendererInput(input);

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

  it("uses raw formula inputs when Show Formulas is enabled", () => {
    const layout = buildGridLayoutMetrics({
      cols: 2,
      rows: 2,
      defaultColumnWidth: 100,
      defaultRowHeight: 24,
    });
    const formulaCell = createCell("=1+2", { kind: "number", value: 3 });
    const readModel = createReadModel(formulaCell);
    const readContext = {};
    const cells: GridRendererSessionCellsSource<
      CanvasCellSourceReadModel,
      typeof readContext
    > = {
      reader: {
        createReadContext: () => readContext,
        getCellReadModel: () => readModel,
        getCellReadModels: () => [readModel],
      },
      renderKey: "formula-cells-v1",
      resolveCellDisplay: () => ({ text: "3" }),
      resolveCellTextAlign: () => "right",
      resolveCellTextColor: () => "",
    };

    const valuesSource = createGridRendererCellSource(layout, cells);
    const formulasSource = createGridRendererCellSource(layout, cells, 1, true);

    expect(valuesSource.resolveDisplayText(readModel)).toBe("3");
    expect(formulasSource.resolveDisplayText(readModel)).toBe("=1+2");
    expect(formulasSource.renderKey).not.toBe(valuesSource.renderKey);
  });

  it("applies conventional default hyperlink color and underline styling", () => {
    const layout = buildGridLayoutMetrics({
      cols: 2,
      rows: 2,
      defaultColumnWidth: 100,
      defaultRowHeight: 24,
    });
    const linkedCell: CellData = {
      input: "Docs",
      value: "Docs",
      hyperlink: { kind: "external", target: "https://example.com" },
    };
    const readModel = createReadModel(linkedCell);
    const cells: GridRendererSessionCellsSource<CanvasCellSourceReadModel, object> = {
      reader: {
        createReadContext: () => ({}),
        getCellReadModel: () => readModel,
        getCellReadModels: () => [readModel],
      },
      renderKey: "hyperlink-cells-v1",
      resolveCellDisplay: () => ({ text: "Docs" }),
      resolveCellTextAlign: () => "left",
      resolveCellTextColor: () => "",
    };

    const source = createGridRendererCellSource(layout, cells);
    expect(source.resolveTextColorOverride(readModel)).toBe(DEFAULT_HYPERLINK_TEXT_COLOR);
    expect(getCanvasCellTextDecorations(linkedCell)).toEqual({
      underline: true,
      strikethrough: false,
    });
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

function createCell(input: string, value: CellData["value"] = input): CellData {
  return {
    input,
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
): CanvasCellSourceReadModel {
  return {
    bounds: createCellBounds(row, col),
    cell,
    isActive: row === 0 && col === 0,
    isEditing: false,
    isSelected: row === 0 && col === 0,
  };
}

function createCellBounds(row: number, col: number): RectBounds {
  return {
    topLeft: { row, col },
    bottomRight: { row, col },
  };
}

function getVisibleWindow(
  renderTransaction: ReturnType<typeof buildGridRenderTransaction>,
) {
  const bodyPane = renderTransaction.cellPanes.find((pane) => pane.id === "body");
  if (!bodyPane) throw new Error("Expected body pane");
  return bodyPane.window;
}
