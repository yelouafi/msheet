import {createWorkbookChartOverlays} from "../workbook-chart-overlay";
import {createWorkbookSession, getWorkbookSlicerReadModel} from "@msheet/session/runtime";
import {createWorkbookSlicerOverlays} from "../workbook-slicer-overlay";
import { describe, expect, it } from "vitest";
import type { SpreadsheetTable, SpreadsheetTableTotalFunction } from "@msheet/core/types";
import { buildGridLayoutMetrics } from "@msheet/grid-layout";
import { createGridCellEditorOverlayViewModel } from "../cell-editor-overlay-view-model";
import { createGridFilterHeaderOverlayViewModel } from "../filter-header-overlay-view-model";
import { createGridTableTotalRowOverlayViewModel } from "../table-total-row-overlay-view-model";
import { createGridSheetObjectAnchorFromSheetRect } from "../sheet-object-anchor";
import { buildGridRenderTransaction } from "../transaction";

const chrome = {
  columnHeaderHeight: 24,
  rowHeaderWidth: 50,
};

describe("sheet overlay primitives", () => {
  it("places slicers with their session-owned semantic read model", async () => {
    const session = createWorkbookSession({rows: 8, cols: 6}, () => {});
    try {
      await session.execute({kind: "sheet.create", name: "Report"});
      await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
        {row: 0, col: 0, input: "Region"}, {row: 1, col: 0, input: "East"}, {row: 2, col: 0, input: "West"},
      ]});
      expect((await session.execute({kind: "pivot.create", name: "Report", sheetId: "sheet-2", anchor: {row: 0, col: 0},
        definition: {rowFieldIds: ["field-region"], columnFieldIds: [], filters: [], measures: []},
        source: {kind: "range", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 2, col: 0}}, fieldIds: ["field-region"], refreshPolicy: "manual"},
      })).status).toBe("committed");
      expect((await session.execute({kind: "slicer.create", definition: {
        sheetId: "sheet-1", name: "Region", zIndex: 2,
        anchor: {cell: {row: 2, col: 2}, offsetX: 10, offsetY: 5, width: 220, height: 280},
        slicer: {fieldId: "field-region", pivotTableIds: ["pivot-1"], sourceId: "pivot-source-1"},
      }})).status).toBe("committed");
      const snapshot = {...session.snapshot(), selectedSheetObjectId: "object-1"};
      const layout = buildGridLayoutMetrics({cols: 6, rows: 8, defaultColumnWidth: 100, defaultRowHeight: 30});
      const transaction = buildGridRenderTransaction({chrome, layout,
        viewport: {height: 500, scrollLeft: 100, scrollTop: 0, width: 420}});
      const model = createWorkbookSlicerOverlays(snapshot, layout, transaction,
        {corner: null, horizontal: null, vertical: null, thickness: 0});
      expect(model.objects).toHaveLength(1);
      expect(model.objects[0]).toMatchObject({id: "object-1", name: "Region", selected: true,
        rect: {height: 280, left: 110, top: 65, width: 220},
        sheetRect: {height: 280, left: 210, top: 65, width: 220},
      });
      expect(model.objects[0].readModel).toEqual(getWorkbookSlicerReadModel(snapshot, "object-1"));
      expect(model.objects[0].members.map(member => member.label)).toEqual(["East", "West"]);
    } finally { session.dispose(); }
  });

  it("places filter headers, totals, editors and chart objects in one captured transaction", async () => {
    const session = createWorkbookSession({rows: 8, cols: 6}, () => {});
    try {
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
      const input = {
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
        tableTotalRow: {},
        tableModel: {
          activeCell: { row: 3, col: 2 },
          activeSheetId: "sheet-1",
          editingCell: null,
          tables: [table],
        },
      } as const;
      expect((await session.pasteText("Month\tRevenue\nJan\t10")).status).toBe("committed");
      const anchor = {cell: {row: 2, col: 2}, offsetX: 10, offsetY: 5, width: 120, height: 80};
      expect((await session.execute({kind: "chart.create", definition: {sheetId: "sheet-1", name: "Chart 1", zIndex: 3, anchor,
        chart: {title: "Chart 1", source: {kind: "range", sheetId: "sheet-1",
          range: {start: {row: 0, col: 0}, end: {row: 1, col: 1}}, orientation: "columns"}},
      }})).status).toBe("committed");
      const snapshot = {...session.snapshot(), selectedSheetObjectId: "object-1"};
      expect(snapshot.workbook.object("object-1")?.anchor).toEqual(anchor);
      const model = {
        cellEditor: createGridCellEditorOverlayViewModel({layout, renderTransaction, source: input.cellEditor}),
        filterHeader: createGridFilterHeaderOverlayViewModel({layout, renderTransaction,
          activeMenuSource: input.filterHeader.activeMenuSource, filterHeaders: input.filterHeader.headers}),
        sheetObjects: createWorkbookChartOverlays(snapshot, layout, renderTransaction,
          {corner: null, horizontal: null, vertical: null, thickness: 0}),
        tableTotalRow: createGridTableTotalRowOverlayViewModel<SpreadsheetTable, SpreadsheetTableTotalFunction>({layout, renderTransaction,
          ...input.tableModel, defaultTotalFunction: "none"}),
      };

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
      expect(model.sheetObjects.objects).toHaveLength(1);
      expect(model.sheetObjects.objects[0]).toMatchObject({
        id: "object-1",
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
          left: 110, top: 65,
          height: 80,
          width: 120,
        },
        selected: true,
        zIndex: 1,
      });
      expect(model.sheetObjects.objects[0]?.sheetRect).toEqual({
        height: 80,
        left: 210,
        top: 65,
        width: 120,
      });
      expect(createGridSheetObjectAnchorFromSheetRect(layout, {
        height: 90, left: 252, top: 74, width: 150,
      })).toEqual({
        cell: {row: 2, col: 3}, height: 90, offsetX: -48, offsetY: 14, width: 150,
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
    } finally {session.dispose();}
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

    const input = {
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
    } as const;
    const model = {cellEditor: createGridCellEditorOverlayViewModel({layout, renderTransaction, source: input.cellEditor})};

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
