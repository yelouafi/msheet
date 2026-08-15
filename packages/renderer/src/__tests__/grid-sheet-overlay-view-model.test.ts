import { describe, expect, it } from "vitest";
import type { SpreadsheetTable } from "@msheet/core/types";
import { createChartRenderViewModel } from "@msheet/charts";
import { buildGridLayoutMetrics } from "@msheet/grid-layout";
import {
  createGridSheetOverlayViewModel,
} from "../grid-sheet-overlay-view-model";
import { createGridSheetObjectOverlayViewModel } from "../sheet-object-overlay-view-model";
import { buildGridRenderTransaction } from "../transaction";

const chrome = {
  columnHeaderHeight: 24,
  rowHeaderWidth: 50,
};

describe("grid sheet overlay view model", () => {
  it("places slicers with their session-owned semantic read model", () => {
    const layout = buildGridLayoutMetrics({
      cols: 6,
      defaultColumnWidth: 100,
      defaultRowHeight: 30,
      rows: 8,
    });
    const renderTransaction = buildGridRenderTransaction({
      chrome,
      layout,
      viewport: {
        height: 500,
        scrollLeft: 100,
        scrollTop: 0,
        width: 420,
      },
    });
    const slicerReadModel = {
      applyCommand: {
        kind: "setPivotSlicerSelection" as const,
        objectId: "slicer-1",
        selectedMemberKeys: ["East", "West"],
      },
      clearCommand: {
        kind: "clearPivotSlicerSelection" as const,
        objectId: "slicer-1",
      },
      connectionOptions: [],
      connections: [],
      fieldId: "field-region",
      fieldName: "Region",
      isActive: false,
      isBusy: false,
      members: [],
      name: "Region",
      objectId: "slicer-1",
      presentation: "list" as const,
      selectedMemberKeys: ["East", "West"],
      sourceId: "source-1",
    };
    const model = createGridSheetObjectOverlayViewModel({
      layout,
      renderTransaction,
      source: {
        objects: [{
          anchor: {
            cell: { row: 2, col: 2 },
            offsetX: 10,
            offsetY: 5,
            width: 220,
            height: 280,
          },
          id: "slicer-1",
          kind: "slicer",
          name: "Region",
          sheetId: "sheet-1",
          slicer: {
            fieldId: "field-region",
            pivotTableIds: ["pivot-1"],
            sourceId: "source-1",
          },
          zIndex: 2,
        }],
        selectedObjectId: "slicer-1",
        slicerReadModelByObjectId: {
          "slicer-1": slicerReadModel,
        },
      },
    });

    expect(model.objects[0]).toMatchObject({
      id: "slicer-1",
      rect: {
        height: 280,
        left: 110,
        top: 65,
        width: 220,
      },
      selected: true,
      sheetRect: {
        height: 280,
        left: 210,
        top: 65,
        width: 220,
      },
      slicerReadModel: {
        fieldName: "Region",
        objectId: "slicer-1",
      },
    });
  });

  it("composes filter header buttons and table total picker into one sheet overlay model", () => {
    const layout = buildGridLayoutMetrics({
      cols: 6,
      defaultColumnWidth: 100,
      defaultRowHeight: 30,
      rows: 8,
    });
    const renderTransaction = buildGridRenderTransaction({
      chrome,
      layout,
      viewport: {
        height: 500,
        scrollLeft: 100,
        scrollTop: 0,
        width: 420,
      },
    });
    const table = createTable();
    const editorCell = {
      input: "100",
      value: { kind: "number" as const, value: 100 },
      format: {
        bold: true,
        fontFamily: "Georgia, serif",
        fontSize: 18,
        italic: true,
        textColor: "#123456",
        underline: true,
      },
    };
    const model = createGridSheetOverlayViewModel({
      cellEditor: {
        bounds: {
          topLeft: { row: 1, col: 0 },
          bottomRight: { row: 1, col: 0 },
        },
        cell: editorCell,
        editingCell: { row: 1, col: 0 },
        sheetId: "sheet-1",
      },
      filterHeader: {
        activeMenuSource: {
          col: 3,
          target: {
            kind: "range",
            sheetId: "sheet-1",
          },
        },
        headers: [{
          bounds: {
            topLeft: { row: 0, col: 1 },
            bottomRight: { row: 5, col: 3 },
          },
          columns: [{
            col: 3,
            filtered: true,
            headerLabel: "Amount",
            sorted: false,
          }],
          target: {
            kind: "range",
            sheetId: "sheet-1",
          },
        }],
      },
      layout,
      renderTransaction,
      sheetObjects: {
        objects: [{
          anchor: {
            cell: { row: 2, col: 2 },
            offsetX: 10,
            offsetY: 5,
            width: 120,
            height: 80,
          },
          id: "sheet-object-1",
          kind: "chart",
          name: "Chart 1",
          sheetId: "sheet-1",
          zIndex: 3,
        }],
        chartViewModelByObjectId: {
          "sheet-object-1": createChartRenderViewModel({
            chart: { title: "Chart 1" },
            data: {
              categories: ["Jan"],
              series: [{ name: "Revenue", values: [10] }],
              source: {
                kind: "range",
                sheetId: "sheet-1",
                range: {
                  start: { row: 0, col: 0 },
                  end: { row: 1, col: 1 },
                },
                orientation: "columns",
              },
            },
            fallbackTitle: "Chart 1",
          }),
        },
        selectedObjectId: "sheet-object-1",
      },
      tableTotalRow: {},
      tableModel: {
        activeCell: { row: 3, col: 2 },
        activeSheetId: "sheet-1",
        editingCell: null,
        tables: [table],
      },
    });

    expect(model.cellEditor).toMatchObject({
      anchorRect: {
        height: 30,
        left: 0,
        top: 30,
        width: 100,
      },
      cellHeight: 30,
      cellWidth: 100,
      editingCell: { row: 1, col: 0 },
      id: "cell-editor:sheet-1:1:0",
      kind: "cell-editor",
      lineHeight: 28,
      rect: {
        height: 30,
        left: -100,
        top: 30,
        width: 100,
      },
      sheetId: "sheet-1",
      textColor: "#123456",
      verticalAlign: "middle",
    });
    expect(model.cellEditor?.editorTextStyle).toMatchObject({
      fontFamily: "Georgia, serif",
      fontSize: "18px",
      fontStyle: "italic",
      fontWeight: "700",
      lineHeight: "28px",
      textAlign: "right",
      textDecorationLine: "underline",
      whiteSpace: "pre",
    });
    expect(model.filterHeader).toMatchObject({
      id: "filter-header-overlay",
      kind: "filter-header-overlay",
    });
    expect(model.filterHeader.buttons).toEqual([{
      col: 3,
      filtered: true,
      headerLabel: "Amount",
      id: "filter-header-button:range:sheet-1:3",
      kind: "filter-header-button",
      rect: {
        height: 18,
        left: 278,
        top: 6,
        width: 18,
      },
      sorted: false,
      target: {
        kind: "range",
        sheetId: "sheet-1",
      },
      targetKey: "range:sheet-1",
    }]);
    expect(model.filterHeader.activeMenuAnchor).toEqual({
      button: model.filterHeader.buttons[0],
      id: "filter-header-menu-anchor:range:sheet-1:3",
      kind: "filter-header-menu-anchor",
      position: {
        left: 278,
        top: 28,
      },
      rect: {
        height: 18,
        left: 278,
        top: 6,
        width: 18,
      },
    });
    expect(model.resizePreview).toBeNull();
    expect(model.sheetObjects.objects).toHaveLength(1);
    expect(model.sheetObjects.objects[0]).toMatchObject({
      anchor: {
        cell: { row: 2, col: 2 },
        offsetX: 10,
        offsetY: 5,
        width: 120,
        height: 80,
      },
      id: "sheet-object-1",
      kind: "sheet-object",
      name: "Chart 1",
      chartViewModel: {
        columnGroups: [{
          bars: [{
            heightRatio: 1,
            seriesName: "Revenue",
            value: 10,
          }],
          name: "Jan",
        }],
        status: "ready",
      },
      rect: {
        height: 80,
        width: 120,
      },
      selected: true,
      zIndex: 3,
    });
    expect(model.sheetObjects.objects[0]?.sheetRect).toEqual({
      height: 80,
      left: 210,
      top: 65,
      width: 120,
    });
    expect(model.sheetObjects.commands.createUpdateAnchorFromSheetRectCommand(
      "sheet-object-1",
      {
        height: 90,
        left: 252,
        top: 74,
        width: 150,
      },
    )).toEqual({
      anchor: {
        cell: { row: 2, col: 3 },
        height: 90,
        offsetX: -48,
        offsetY: 14,
        width: 150,
      },
      kind: "updateSheetObjectAnchor",
      objectId: "sheet-object-1",
    });
    expect(model.tableTotalRow).toMatchObject({
      activeCell: { row: 3, col: 2 },
      buttonRect: {
        height: 24,
        left: 199,
        top: 93,
        width: 22,
      },
      columnIndex: 1,
      id: "table-total-row-picker:table-1:1",
      kind: "table-total-row-picker",
      table,
      tableId: "table-1",
      totalFunction: "sum",
    });
  });

  it("positions the cell editor relative to the sheet overlay host when scrolled", () => {
    const layout = buildGridLayoutMetrics({
      cols: 10,
      defaultColumnWidth: 100,
      defaultRowHeight: 30,
      rows: 20,
    });
    const renderTransaction = buildGridRenderTransaction({
      chrome,
      layout,
      viewport: {
        height: 350,
        scrollLeft: 100,
        scrollTop: 150,
        width: 420,
      },
    });

    const model = createGridSheetOverlayViewModel({
      cellEditor: {
        bounds: {
          topLeft: { row: 7, col: 3 },
          bottomRight: { row: 7, col: 3 },
        },
        cell: undefined,
        editingCell: { row: 7, col: 3 },
        sheetId: "sheet-1",
      },
      filterHeader: {
        headers: [],
      },
      layout,
      renderTransaction,
      tableTotalRow: {},
      tableModel: {
        activeCell: { row: 7, col: 3 },
        activeSheetId: "sheet-1",
        editingCell: { row: 7, col: 3 },
        tables: [],
      },
    });

    expect(model.cellEditor?.anchorRect).toEqual({
      height: 30,
      left: 300,
      top: 210,
      width: 100,
    });
    expect(model.cellEditor?.rect).toEqual({
      height: 30,
      left: 200,
      top: 60,
      width: 100,
    });
  });

  it("places checkbox hit targets in the scrolled sheet overlay host", () => {
    const layout = buildGridLayoutMetrics({
      cols: 10,
      defaultColumnWidth: 100,
      defaultRowHeight: 30,
      rows: 20,
    });
    const renderTransaction = buildGridRenderTransaction({
      chrome,
      layout,
      viewport: {
        height: 350,
        scrollLeft: 100,
        scrollTop: 150,
        width: 420,
      },
    });

    const model = createGridSheetOverlayViewModel({
      checkboxes: [{
        readModel: {
          coord: { row: 7, col: 3 },
          input: "",
          ruleId: "dv-1",
          sheetId: "sheet-1",
          state: "blank",
          toggleCommand: {
            kind: "toggleCheckbox",
            sheetId: "sheet-1",
            coord: { row: 7, col: 3 },
          },
          value: null,
        },
        stickyX: false,
        stickyY: false,
      }],
      filterHeader: {
        headers: [],
      },
      layout,
      renderTransaction,
      tableTotalRow: {},
      tableModel: {
        activeCell: { row: 7, col: 3 },
        activeSheetId: "sheet-1",
        editingCell: null,
        tables: [],
      },
    });

    expect(model.checkboxes[0]).toMatchObject({
      id: "checkbox:sheet-1:7:3:",
      buttonRect: { height: 18, left: 241, top: 66, width: 18 },
      readModel: { state: "blank" },
    });
  });
});

function createTable(): SpreadsheetTable {
  return {
    columns: [
      { id: "column-1", index: 0, name: "Name" },
      { id: "column-2", index: 1, name: "Amount", total: { function: "sum" } },
      { id: "column-3", index: 2, name: "Date" },
    ],
    hasHeaders: true,
    id: "table-1",
    name: "Table1",
    range: {
      start: { row: 1, col: 1 },
      end: { row: 3, col: 3 },
    },
    sheetId: "sheet-1",
    showTotals: true,
  };
}
