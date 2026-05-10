import { describe, expect, it } from "vitest";
import { buildGridLayoutMetrics } from "@msheet/grid-layout";
import {
  createGridInteractionController,
} from "../grid-interaction-controller";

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
  });
});
