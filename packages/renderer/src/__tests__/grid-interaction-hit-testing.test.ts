import { describe, expect, it } from "vitest";
import { DEFAULT_COL_WIDTH, DEFAULT_ROW_HEIGHT } from "@msheet/core/spreadsheet-defaults";
import type { SelectionState, SpreadsheetTable } from "@msheet/core/types";
import { buildGridLayoutMetrics } from "@msheet/grid-layout";
import {
  createGridInteractionFrameModel,
  createGridInteractionFrameModelFromSections,
  hitTestGridInteraction,
  resolveGridBodyOverlayHit,
  resolveGridCellHit,
  resolveGridColumnHeaderAtPoint,
  resolveGridHeaderHit,
  resolveGridInteractionFrameBodyOverlayHit,
  resolveGridInteractionFrameCellHit,
  resolveGridInteractionFrameColumnHeaderAtPoint,
  resolveGridInteractionFrameHeaderHit,
  resolveGridInteractionFrameTableSelectionHit,
  resolveGridTableSelectionHit,
} from "../grid-interaction-hit-testing";
import { buildGridRenderTransaction } from "../transaction";

const chrome = {
  columnHeaderHeight: 24,
  rowHeaderWidth: 50,
};

function createLayout() {
  return buildGridLayoutMetrics({
    cols: 20,
    defaultColumnWidth: DEFAULT_COL_WIDTH,
    defaultRowHeight: DEFAULT_ROW_HEIGHT,
    rows: 100,
  });
}

function createTransaction() {
  return buildGridRenderTransaction({
    chrome,
    layout: createLayout(),
    viewport: {
      height: 240,
      scrollLeft: 0,
      scrollTop: 0,
      width: 420,
    },
  });
}

function createTable(): SpreadsheetTable {
  return {
    columns: [
      { id: "col-1", index: 0, name: "Product" },
      { id: "col-2", index: 1, name: "Qty" },
      { id: "col-3", index: 2, name: "Price" },
    ],
    hasHeaders: true,
    id: "table-1",
    name: "Table1",
    range: {
      end: { row: 3, col: 2 },
      start: { row: 0, col: 0 },
    },
    sheetId: "sheet-1",
    style: {
      bandedColumns: false,
      bandedRows: true,
      firstColumn: false,
      lastColumn: false,
      showFilterButtons: true,
      showHeaderRow: true,
    },
  };
}

describe("grid interaction hit testing", () => {
  it("returns header hits before body cell hits", () => {
    const layout = createLayout();

    expect(hitTestGridInteraction({
      cell: true,
      header: true,
      layout,
      point: { x: chrome.rowHeaderWidth + DEFAULT_COL_WIDTH + 12, y: 12 },
      renderTransaction: createTransaction(),
    })).toEqual({
      header: {
        col: 1,
        kind: "column",
        resizeCol: null,
        resizeWidth: 0,
      },
      kind: "header",
    });
  });

  it("falls back to body cell hits", () => {
    const layout = createLayout();

    expect(hitTestGridInteraction({
      cell: true,
      header: true,
      layout,
      point: { x: chrome.rowHeaderWidth + DEFAULT_COL_WIDTH + 10, y: chrome.columnHeaderHeight + 10 },
      renderTransaction: createTransaction(),
    })).toMatchObject({
      cell: { col: 1, row: 0 },
      kind: "cell",
      sheetPoint: { x: DEFAULT_COL_WIDTH + 10, y: 10 },
    });
  });

  it("returns fill handle hits before body cells", () => {
    const layout = createLayout();
    const selection: SelectionState = {
      activeCell: { row: 0, col: 0 },
      ranges: [
        {
          end: { row: 0, col: 0 },
          start: { row: 0, col: 0 },
        },
      ],
    };

    expect(hitTestGridInteraction({
      cell: true,
      fillHandle: { selection },
      layout,
      point: {
        x: chrome.rowHeaderWidth + DEFAULT_COL_WIDTH - 1,
        y: chrome.columnHeaderHeight + DEFAULT_ROW_HEIGHT - 1,
      },
      renderTransaction: createTransaction(),
    })).toMatchObject({
      cursor: "crosshair",
      kind: "fill-handle",
    });
  });

  it("returns table resize and table selection hits", () => {
    const layout = createLayout();
    const table = createTable();
    const renderTransaction = createTransaction();

    expect(hitTestGridInteraction({
      layout,
      point: {
        x: chrome.rowHeaderWidth + (3 * DEFAULT_COL_WIDTH) - 1,
        y: chrome.columnHeaderHeight + (4 * DEFAULT_ROW_HEIGHT) - 1,
      },
      renderTransaction,
      tableResize: {
        activeCell: { row: 1, col: 1 },
        activeSheetId: "sheet-1",
        tables: [table],
      },
    })).toMatchObject({
      cursor: "nwse-resize",
      kind: "table-resize",
      table,
    });

    expect(hitTestGridInteraction({
      layout,
      point: { x: chrome.rowHeaderWidth + DEFAULT_COL_WIDTH + 10, y: chrome.columnHeaderHeight + 3 },
      renderTransaction,
      tableSelection: {
        activeSheetId: "sheet-1",
        tables: [table],
      },
    })).toEqual({
      kind: "table-selection",
      tableSelection: {
        bounds: {
          bottomRight: { row: 3, col: 1 },
          topLeft: { row: 1, col: 1 },
        },
        includeHeaders: false,
        kind: "column",
        tableId: "table-1",
      },
    });
  });

  it("resolves typed interaction helpers from frame models", () => {
    const layout = createLayout();
    const renderTransaction = createTransaction();
    const selection: SelectionState = {
      activeCell: { row: 0, col: 0 },
      ranges: [
        {
          end: { row: 0, col: 0 },
          start: { row: 0, col: 0 },
        },
      ],
    };
    const table = createTable();
    const tableModel = {
      activeCell: { row: 1, col: 1 },
      activeSheetId: "sheet-1",
      editingCell: null,
      tables: [table],
    };

    expect(resolveGridCellHit({
      layout,
      point: {
        x: chrome.rowHeaderWidth + DEFAULT_COL_WIDTH + 10,
        y: chrome.columnHeaderHeight + 10,
      },
      renderTransaction,
    })).toEqual({ col: 1, row: 0 });

    expect(resolveGridBodyOverlayHit({
      fillModel: {
        editingCell: null,
        selection,
      },
      layout,
      point: {
        x: chrome.rowHeaderWidth + DEFAULT_COL_WIDTH - 1,
        y: chrome.columnHeaderHeight + DEFAULT_ROW_HEIGHT - 1,
      },
      renderTransaction,
      tableModel,
    })).toMatchObject({
      cursor: "crosshair",
      kind: "fill-handle",
    });

    expect(resolveGridTableSelectionHit({
      layout,
      point: { x: chrome.rowHeaderWidth + DEFAULT_COL_WIDTH + 10, y: chrome.columnHeaderHeight + 3 },
      renderTransaction,
      tableModel,
    })).toMatchObject({
      kind: "column",
      tableId: "table-1",
    });

    expect(resolveGridHeaderHit({
      layout,
      point: { x: chrome.rowHeaderWidth + DEFAULT_COL_WIDTH + 12, y: 12 },
      renderTransaction,
    })).toMatchObject({
      col: 1,
      kind: "column",
    });

    expect(resolveGridColumnHeaderAtPoint({
      layout,
      point: { x: chrome.rowHeaderWidth + DEFAULT_COL_WIDTH + 12, y: 0 },
      renderTransaction,
    })).toBe(1);

    const frameModel = createGridInteractionFrameModel({
      fillModel: {
        editingCell: null,
        selection,
      },
      layout,
      renderTransaction,
      tableModel,
    });
    const frameModelFromSections = createGridInteractionFrameModelFromSections({
      layout,
      overlays: {
        fillModel: {
          editingCell: null,
          selection,
          spillAnchor: null,
        },
      },
      renderTransaction,
      tables: {
        tableModel,
      },
    });

    expect(resolveGridInteractionFrameCellHit({
      frameModel,
      point: {
        x: chrome.rowHeaderWidth + DEFAULT_COL_WIDTH + 10,
        y: chrome.columnHeaderHeight + 10,
      },
    })).toEqual({ col: 1, row: 0 });

    expect(resolveGridInteractionFrameBodyOverlayHit({
      frameModel,
      point: {
        x: chrome.rowHeaderWidth + DEFAULT_COL_WIDTH - 1,
        y: chrome.columnHeaderHeight + DEFAULT_ROW_HEIGHT - 1,
      },
    })).toMatchObject({
      cursor: "crosshair",
      kind: "fill-handle",
    });

    expect(resolveGridInteractionFrameTableSelectionHit({
      frameModel,
      point: { x: chrome.rowHeaderWidth + DEFAULT_COL_WIDTH + 10, y: chrome.columnHeaderHeight + 3 },
    })).toMatchObject({
      kind: "column",
      tableId: "table-1",
    });

    expect(resolveGridInteractionFrameHeaderHit({
      frameModel,
      point: { x: chrome.rowHeaderWidth + DEFAULT_COL_WIDTH + 12, y: 12 },
    })).toMatchObject({
      col: 1,
      kind: "column",
    });

    expect(resolveGridInteractionFrameColumnHeaderAtPoint({
      frameModel,
      point: { x: chrome.rowHeaderWidth + DEFAULT_COL_WIDTH + 12, y: 0 },
    })).toBe(1);
    expect(frameModelFromSections.fillModel.selection).toBe(selection);
    expect(frameModelFromSections.tableModel).toBe(tableModel);
    expect(frameModelFromSections.renderTransaction).toBe(renderTransaction);
  });
});
