import { describe, expect, it } from "vitest";
import { DEFAULT_COL_WIDTH, DEFAULT_ROW_HEIGHT } from "@msheet/core/spreadsheet-defaults";
import { createBorderEdgeKey } from "@msheet/core/borders";
import type { BorderOverlayState } from "../border-overlay";
import { buildGridLayoutMetrics } from "@msheet/grid-layout";
import type { RectBounds } from "@msheet/core/bounds";
import type { PivotTableCellStyleReadModel } from "@msheet/session";
import type {
  CellCoord,
  SelectionState,
  SpreadsheetTable,
} from "@msheet/core/types";
import {
  createGridFrameModel,
  type GridFrameCellModel,
} from "../grid-frame-model";
import { buildGridRenderTransaction } from "../transaction";

const chrome = {
  columnHeaderHeight: 24,
  rowHeaderWidth: 50,
};
const activeCell: CellCoord = { row: 0, col: 0 };
const selection: SelectionState = {
  activeCell,
  ranges: [{
    start: activeCell,
    end: activeCell,
  }],
};
const emptyBorderState: BorderOverlayState = {
  borderEdges: {},
  hiddenColumns: {},
  hiddenRows: {},
  merges: {},
};

describe("grid frame model", () => {
  it("tints table-banded and pivot-styled cells inside the selection", () => {
    const table = createTable();
    table.range.end = {row: 3, col: 1};
    const cellModel = createCellModel([
      {bounds: {topLeft: {row: 1, col: 1}, bottomRight: {row: 1, col: 1}}, displayText: "table"},
      {bounds: {topLeft: {row: 2, col: 2}, bottomRight: {row: 2, col: 2}}, displayText: "pivot",
        pivotTableStyle: {styleId: "lightGreen", role: "value", bodyRowIndex: 0, dataColumnIndex: 0,
          bandedRows: true, bandedColumns: false, showColumnHeaders: true, showRowHeaders: true}},
    ]);
    cellModel.tables = [table];
    const frame = createSelectionFrame(cellModel, {
      activeCell: {row: 0, col: 0}, ranges: [{start: {row: 0, col: 0}, end: {row: 5, col: 3}}],
    });
    expect(frame.cellPanes).toHaveLength(1);
    expect(frame.cellPanes[0].cells).toHaveLength(2);
    expect(frame.cellPanes[0].cells).toMatchObject([
      {backgroundColor: "#eef7fb", selectionBackgroundColor: "#e8f0fe"},
      {backgroundColor: "#edf6e9", selectionBackgroundColor: "#e8f0fe"},
    ]);
  });

  it("leaves a merge containing the active cell untinted and tints another selected merge", () => {
    const frame = createSelectionFrame(createCellModel([
      {bounds: {topLeft: {row: 1, col: 1}, bottomRight: {row: 2, col: 2}}, displayText: "active merge"},
      {bounds: {topLeft: {row: 4, col: 1}, bottomRight: {row: 5, col: 2}}, displayText: "selected merge"},
    ]), {activeCell: {row: 2, col: 2}, ranges: [{start: {row: 1, col: 1}, end: {row: 5, col: 3}}]});
    expect(frame.cellPanes).toHaveLength(1);
    expect(frame.cellPanes[0].cells).toHaveLength(2);
    expect(frame.cellPanes[0].cells[0]).not.toHaveProperty("selectionBackgroundColor");
    expect(frame.cellPanes[0].cells[1].selectionBackgroundColor).toBe("#e8f0fe");
  });

  it("assembles cell panes and overlay command groups from frame inputs", () => {
    const layout = createLayout();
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
    const bodyPane = renderTransaction.cellPanes.find((pane) => pane.id === "body");
    if (!bodyPane) throw new Error("Expected body pane");

    const model = createGridFrameModel({
      borderState: emptyBorderState,
      cellModel: createCellModel([{
        bounds: {
          topLeft: activeCell,
          bottomRight: activeCell,
        },
        displayText: "A1",
      }]),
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
      headerSelection: selection,
      layout,
      refHighlightModel: {
        activeSheetName: "Sheet1",
        editingSheetName: "Sheet1",
        formulaRefs: [],
      },
      renderTransaction,
      tableModel: {
        activeCell,
        activeSheetId: "sheet-1",
        editingCell: null,
        tables: [createTable()],
      },
      visibleWindow: bodyPane.window,
    });

    expect(model.cellPanes).toHaveLength(renderTransaction.cellPanes.length);
    expect(model.cellPanes[0]?.pane).toEqual(bodyPane);
    expect(model.cellPanes[0]?.cells).toHaveLength(1);
    expect(model.cellPanes[0]?.cells[0]?.displayValue).toBe("A1");
    expect(model.tableRegions).toEqual([{
      active: true,
      bounds: {
        topLeft: activeCell,
        bottomRight: {
          row: 1,
          col: 1,
        },
      },
      id: "table-1",
      name: "Table1",
      showTotals: false,
    }]);
    expect(model.overlayCommandGroups).toHaveLength(6);
    expect(model.overlayCommandGroups[1]?.length).toBeGreaterThan(0);
    expect(model.overlayCommandGroups[3]?.length).toBeGreaterThan(0);
  });

  it("suppresses selection commands while editing", () => {
    const layout = createLayout();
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
    const bodyPane = renderTransaction.cellPanes.find((pane) => pane.id === "body");
    if (!bodyPane) throw new Error("Expected body pane");

    const model = createGridFrameModel({
      borderState: emptyBorderState,
      cellModel: createCellModel(),
      clipboardModel: {
        activeSheetId: "sheet-1",
        clipboard: null,
        clipboardMode: null,
        showClipboardOverlay: false,
      },
      fillModel: {
        editingCell: activeCell,
        selection,
        spillAnchor: null,
      },
      headerSelection: selection,
      layout,
      refHighlightModel: {
        activeSheetName: "Sheet1",
        editingSheetName: "Sheet1",
        formulaRefs: [],
      },
      renderTransaction,
      tableModel: {
        activeCell,
        activeSheetId: "sheet-1",
        editingCell: null,
        tables: [],
      },
      visibleWindow: bodyPane.window,
    });

    expect(model.overlayCommandGroups[3]).toEqual([]);
  });

  it("keeps borders and selections when worksheet gridlines are hidden", () => {
    const layout = createLayout();
    const renderTransaction = buildGridRenderTransaction({
      chrome,
      layout,
      viewport: { height: 160, scrollLeft: 0, scrollTop: 0, width: 260 },
    });
    const bodyPane = renderTransaction.cellPanes.find((pane) => pane.id === "body");
    if (!bodyPane) throw new Error("Expected body pane");

    const model = createGridFrameModel({
      borderState: {
        ...emptyBorderState,
        borderEdges: {
          [createBorderEdgeKey("horizontal", 1, 0)]: {
            start: {
              order: 0,
              style: { color: "#ff0000", lineStyle: "solid", width: 1 },
            },
          },
        },
      },
      cellModel: createCellModel(),
      clipboardModel: {
        activeSheetId: "sheet-1",
        clipboard: null,
        clipboardMode: null,
        showClipboardOverlay: false,
      },
      fillModel: { editingCell: null, selection, spillAnchor: null },
      headerSelection: selection,
      layout,
      refHighlightModel: {
        activeSheetName: "Sheet1",
        editingSheetName: "Sheet1",
        formulaRefs: [],
      },
      renderTransaction,
      showGridlines: false,
      tableModel: {
        activeCell,
        activeSheetId: "sheet-1",
        editingCell: null,
        tables: [],
      },
      visibleWindow: bodyPane.window,
    });

    expect(model.showGridlines).toBe(false);
    expect(model.overlayCommandGroups[2]?.length).toBeGreaterThan(0);
    expect(model.overlayCommandGroups[3]?.length).toBeGreaterThan(0);
  });

  it("suppresses selection commands while an active reference highlight owns selection feedback", () => {
    const layout = createLayout();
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
    const bodyPane = renderTransaction.cellPanes.find((pane) => pane.id === "body");
    if (!bodyPane) throw new Error("Expected body pane");

    const model = createGridFrameModel({
      borderState: emptyBorderState,
      cellModel: createCellModel(),
      clipboardModel: {
        activeSheetId: "sheet-1",
        clipboard: null,
        clipboardMode: null,
        showClipboardOverlay: false,
      },
      fillModel: {
        editingCell: null,
        selection,
        spillAnchor: null,
      },
      headerSelection: selection,
      layout,
      refHighlightModel: {
        activeSheetName: "Sheet1",
        editingSheetName: "Sheet1",
        formulaRefs: [{
          cells: [activeCell],
          color: "#1a73e8",
          suppressSelectionOverlay: true,
        }],
      },
      renderTransaction,
      tableModel: {
        activeCell,
        activeSheetId: "sheet-1",
        editingCell: null,
        tables: [],
      },
      visibleWindow: bodyPane.window,
    });

    expect(model.overlayCommandGroups[0]?.length).toBeGreaterThan(0);
    expect(model.overlayCommandGroups[3]).toEqual([]);
  });
});

interface TestReadModel {
  bounds: RectBounds;
  displayText: string;
  pivotTableStyle?: PivotTableCellStyleReadModel;
}

function createCellModel(readModels: TestReadModel[] = []): GridFrameCellModel<TestReadModel> {
  return {
    sourceProvider: {
      createSource: (model, rect) => ({
        bounds: model.bounds,
        displayText: model.displayText,
        pivotTableStyle: model.pivotTableStyle,
        explicitBackgroundColor: null,
        font: "400 13px sans-serif",
        fontSize: 13,
        forcedBoldFont: "700 13px sans-serif",
        hiddenFont: "400 13px sans-serif",
        isActive: false,
        isEditing: false,
        isSelected: false,
        lineHeight: 20,
        rect,
        strikethrough: false,
        textAlign: "left",
        textClipRect: {
          left: rect.left,
          width: rect.width,
        },
        textColorOverride: null,
        underline: false,
        verticalAlign: "middle",
        wrapStyle: "overflow",
      }),
      getReadModels: () => readModels,
    },
    tables: [],
  };
}

function createSelectionFrame(cellModel: GridFrameCellModel<TestReadModel>, selected: SelectionState) {
  const layout = createLayout();
  const renderTransaction = buildGridRenderTransaction({chrome, layout,
    viewport: {width: 700, height: 200, scrollLeft: 0, scrollTop: 0}});
  return createGridFrameModel({
    borderState: emptyBorderState, cellModel,
    clipboardModel: {activeSheetId: "sheet-1", clipboard: null, clipboardMode: null, showClipboardOverlay: false},
    fillModel: {editingCell: null, selection: selected, spillAnchor: null},
    headerSelection: selected, layout,
    refHighlightModel: {activeSheetName: "Sheet1", editingSheetName: "Sheet1", formulaRefs: []},
    renderTransaction,
    tableModel: {activeCell: selected.activeCell, activeSheetId: "sheet-1", editingCell: null, tables: cellModel.tables ?? []},
    visibleWindow: renderTransaction.cellPanes[0].window,
  });
}

function createTable(): SpreadsheetTable {
  return {
    columns: [
      { id: "col-1", index: 0, name: "A" },
      { id: "col-2", index: 1, name: "B" },
    ],
    hasHeaders: true,
    id: "table-1",
    name: "Table1",
    range: {
      start: activeCell,
      end: { row: 1, col: 1 },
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

function createLayout() {
  return buildGridLayoutMetrics({
    cols: 6,
    rows: 6,
    defaultColumnWidth: DEFAULT_COL_WIDTH,
    defaultRowHeight: DEFAULT_ROW_HEIGHT,
  });
}
