import { describe, expect, it } from "vitest";
import { buildGridLayoutMetrics } from "@msheet/grid-layout";
import { createGridInteractionFrameModel } from "../grid-interaction-hit-testing";
import {
  createGridInteractionController,
} from "../grid-interaction-controller";
import { buildGridRenderTransaction } from "../transaction";

describe("grid interaction controller", () => {
  it("creates drag lifecycle controllers from one renderer facade", () => {
    const controller = createGridInteractionController();

    const autofill = controller.createAutofillDrag({
      resolvePreview: (target) => ({ label: `${target.row}:${target.col}` }),
    });
    const autofillModel = autofill.update({
      model: autofill.start(),
      target: { row: 2, col: 3 },
    });
    expect(autofill.getPreview(autofillModel)).toEqual({ label: "2:3" });

    const cellPointer = controller.createCellPointerDrag({
      startCell: { row: 0, col: 0 },
    });
    expect(cellPointer.update({
      model: cellPointer.start(),
      target: { row: 1, col: 1 },
    }).intent).toEqual({
      coord: { row: 1, col: 1 },
      kind: "move-cell-pointer-drag",
    });

    const headerSelection = controller.createHeaderSelectionDrag({ axis: "row" });
    expect(headerSelection.update({
      model: headerSelection.start(),
      target: { axis: "row", row: 4 },
    }).intent).toEqual({
      kind: "extend-row-header-selection",
      row: 4,
    });

    const tableResize = controller.createTableResizeDrag({
      layout: buildGridLayoutMetrics({
        cols: 2,
        defaultColumnWidth: 100,
        defaultRowHeight: 24,
        rows: 2,
      }),
      table: {
        columns: [{ id: "col-1", index: 0, name: "Name" }],
        hasHeaders: true,
        id: "table-1",
        name: "Table1",
        range: {
          end: { row: 0, col: 0 },
          start: { row: 0, col: 0 },
        },
        sheetId: "sheet-1",
      },
    });
    expect(tableResize.getPreview(tableResize.start())).toEqual({
      tableId: "table-1",
      bounds: {
        topLeft: { row: 0, col: 0 },
        bottomRight: { row: 0, col: 0 },
      },
    });
  });

  it("resolves non-drag interaction intents from the same facade", () => {
    const controller = createGridInteractionController();
    const selection = {
      activeCell: { row: 0, col: 0 },
      ranges: [{ start: { row: 0, col: 1 }, end: { row: 9, col: 1 } }],
    };

    expect(controller.isSelectionWholeColumn(selection, 1, 10)).toBe(true);
    expect(controller.resolveBodyContextMenuTarget({
      cols: 5,
      coord: { row: 3, col: 1 },
      rows: 10,
      selection,
    })).toEqual({
      coord: { row: 3, col: 1 },
      kind: "column",
      selected: true,
    });

    expect(controller.resolveHeaderCursor({
      col: 2,
      kind: "column",
      resizeCol: 2,
      resizeWidth: 100,
    })).toBe("col-resize");
    expect(controller.resolveHeaderMouseDownIntent({
      additive: false,
      hit: {
        col: 2,
        kind: "column",
        resizeCol: null,
        resizeWidth: 0,
      },
      shift: true,
    })).toEqual({
      additive: false,
      col: 2,
      kind: "select-column",
      shift: true,
    });

    expect(controller.resolveBodyOverlayCursor({
      cursor: "crosshair",
      fillHandleRect: { height: 7, left: 20, top: 20, width: 7 },
      frame: {
        rect: { height: 24, left: 0, top: 0, width: 64 },
        sides: {
          bottom: null,
          left: null,
          right: null,
          top: null,
        },
      },
      kind: "fill-handle",
    })).toBe("crosshair");
    expect(controller.resolveTableSelectionCursor({
      bounds: {
        bottomRight: { row: 3, col: 1 },
        topLeft: { row: 1, col: 1 },
      },
      includeHeaders: false,
      kind: "column",
      tableId: "table-1",
    })).toContain("svg");
    expect(controller.findActiveTable([{
      columns: [{ id: "col-1", index: 0, name: "Name" }],
      hasHeaders: true,
      id: "table-1",
      name: "Table1",
      range: {
        end: { row: 3, col: 2 },
        start: { row: 1, col: 1 },
      },
      sheetId: "sheet-1",
    }], "sheet-1", { row: 2, col: 1 })?.id).toBe("table-1");
  });

  it("resolves frame hit tests from the same facade", () => {
    const controller = createGridInteractionController();
    const layout = buildGridLayoutMetrics({
      cols: 5,
      defaultColumnWidth: 100,
      defaultRowHeight: 24,
      rows: 5,
    });
    const chrome = {
      columnHeaderHeight: 24,
      rowHeaderWidth: 50,
    };
    const renderTransaction = buildGridRenderTransaction({
      chrome,
      layout,
      viewport: {
        height: 160,
        scrollLeft: 0,
        scrollTop: 0,
        width: 320,
      },
    });
    const frameModel = createGridInteractionFrameModel({
      fillModel: {
        editingCell: null,
        selection: {
          activeCell: { row: 0, col: 0 },
          ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
        },
      },
      layout,
      renderTransaction,
      tableModel: {
        activeCell: { row: 0, col: 0 },
        activeSheetId: "sheet-1",
        editingCell: null,
        tables: [],
      },
    });

    expect(controller.resolveFrameCellHit({
      frameModel,
      point: {
        x: chrome.rowHeaderWidth + 100 + 10,
        y: chrome.columnHeaderHeight + 10,
      },
    })).toEqual({ row: 0, col: 1 });
    expect(controller.resolveCellHit({
      layout,
      point: {
        x: chrome.rowHeaderWidth + 100 + 10,
        y: chrome.columnHeaderHeight + 10,
      },
      renderTransaction,
    })).toEqual({ row: 0, col: 1 });
    expect(controller.resolveFrameColumnHeaderAtPoint({
      frameModel,
      point: {
        x: chrome.rowHeaderWidth + 100 + 10,
        y: 0,
      },
    })).toBe(1);
  });
});
