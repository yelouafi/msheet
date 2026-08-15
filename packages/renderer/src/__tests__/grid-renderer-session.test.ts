import { describe, expect, it } from "vitest";
import { buildGridLayoutMetrics } from "@msheet/grid-layout";
import type {
  FormulaAutocompleteResult,
  FormulaRef,
  FormulaSignatureHelpResult,
} from "@msheet/formula-language";
import type { SpreadsheetPageLayoutReadModel } from "@msheet/session";
import {
  DEFAULT_COL_WIDTH,
  DEFAULT_ROW_HEIGHT,
} from "@msheet/core/spreadsheet-defaults";
import type {
  CellCoord,
  CellData,
  DataValidationListSource,
  SelectionState,
  SpreadsheetTable,
  Worksheet,
} from "@msheet/core/types";
import {
  DEFAULT_GRID_RENDER_WINDOW_OVERSCAN,
  createGridRendererBorderOverlayKeysFromSession,
  createGridRendererCellEditorOverlayFromSession,
  createGridRendererCellsSourceFromSession,
  createGridRendererClipboardFromSession,
  createGridRendererContextMenuModelFromSession,
  createGridRendererDataValidationDropdownFromSession,
  createGridRendererFillFromSession,
  createGridRendererFreezeFromSession,
  createGridRendererInputFromSession,
  createGridRendererLayoutFromSession,
  createGridRendererLayoutMetrics,
  createGridRendererReferenceHighlightsFromSession,
  createGridRendererRenderKeyFromSession,
  createGridRendererSheetOverlaysFromSession,
  createGridRendererTablesFromSession,
  createGridRendererWindowStateInputFromSession,
  syncGridRendererWindowState,
  type GridRendererSession,
  type GridRendererSessionWithCells,
  type GridRendererSessionFilterHeaderMenuInput,
} from "../grid-renderer-session";
import type {
  GridCellEditorFormulaRefTextSegment,
} from "../cell-editor-overlay-view-model";
import type {
  CanvasCellSourceReadModel,
} from "../sheet-canvas-cell-model";
import {
  DEFAULT_GRID_RENDER_SURFACE_CHROME,
  buildGridRenderTransaction,
} from "../transaction";

const selection: SelectionState = {
  activeCell: { row: 4, col: 2 },
  ranges: [{
    start: { row: 4, col: 2 },
    end: { row: 4, col: 2 },
  }],
};

describe("grid renderer session", () => {
  it("passes resolved range and named-range dropdown read models through unchanged", () => {
    const sources: DataValidationListSource[] = [
      {
        kind: "range",
        sheetId: "sheet-1",
        range: { start: { row: 0, col: 4 }, end: { row: 1, col: 4 } },
      },
      { kind: "namedRange", name: "Statuses" },
    ];
    for (const source of sources) {
      const readModel = {
        activeCell: { row: 0, col: 0 },
        currentValue: "",
        options: [{
          command: {
            kind: "selectListValue" as const,
            sheetId: "sheet-1",
            coord: { row: 0, col: 0 },
            value: "Open",
          },
          label: "Open",
          selected: false,
          value: "Open",
        }],
        ruleId: "dv-1",
        sheetId: "sheet-1",
        source,
      };
      const session = {
        dataValidation: {
          getDropdownReadModel: () => readModel,
        },
        getState: () => ({
          activeSheetId: "sheet-1",
          editingCell: null,
          selection,
        }),
      } as unknown as GridRendererSession;

      expect(createGridRendererDataValidationDropdownFromSession(session)?.readModel)
        .toEqual(readModel);
    }
  });

  it("derives a context menu model from the provided session and kind", () => {
    const session = {
      gridContextMenu: {
        getModel: (kind: "cell" | "row") => ({
          id: `context-menu:${kind}`,
          kind,
        }),
      },
    };

    expect(createGridRendererContextMenuModelFromSession(
      session,
      "cell",
    )).toEqual({
      id: "context-menu:cell",
      kind: "cell",
    });
    expect(createGridRendererContextMenuModelFromSession(
      session,
      null,
    )).toBeNull();
  });

  it("derives active sheet layout metrics from session state", () => {
    const activeSheet = {
      ...createSheet("Sheet1"),
      columnWidths: { 1: 150 },
      filteredRows: { 3: true },
      hiddenColumns: { 2: true },
      hiddenRows: { 1: true },
      rowHeights: { 2: 40 },
    };
    const session = createSession({
      sheets: {
        "sheet-1": activeSheet,
      },
    });

    expect(createGridRendererLayoutFromSession(session)).toEqual(
      createGridRendererLayoutMetrics(4, 4, activeSheet),
    );
    expect(createGridRendererLayoutFromSession(session).columnBoundaries).toEqual([
      0,
      DEFAULT_COL_WIDTH,
      DEFAULT_COL_WIDTH + 150,
      DEFAULT_COL_WIDTH + 150,
      (DEFAULT_COL_WIDTH * 2) + 150,
    ]);
    expect(createGridRendererLayoutFromSession(session).rowBoundaries).toEqual([
      0,
      DEFAULT_ROW_HEIGHT,
      DEFAULT_ROW_HEIGHT,
      DEFAULT_ROW_HEIGHT + 40,
      DEFAULT_ROW_HEIGHT + 40,
    ]);
    expect(createGridRendererLayoutMetrics(2, 2, null)).toEqual(
      buildGridLayoutMetrics({
        cols: 2,
        defaultColumnWidth: DEFAULT_COL_WIDTH,
        defaultRowHeight: DEFAULT_ROW_HEIGHT,
        rows: 2,
      }),
    );
  });

  it("derives border keys, display settings, and render key from session data", () => {
    const activeTable = createTable("table-1", "sheet-1");
    const inactiveTable = createTable("table-2", "sheet-2");
    const session = createSession({
      sheets: {
        "sheet-1": createSheet("Sheet1"),
        "sheet-2": createSheet("Sheet2"),
      },
      tables: {
        [activeTable.id]: activeTable,
        [inactiveTable.id]: inactiveTable,
      },
    });
    const cells = createGridRendererCellsSourceFromSession(session);
    const renderKey = JSON.parse(cells.renderKey);

    expect(cells.reader.createReadContext()).toBe(undefined);
    expect(cells.resolveCellDisplay({ input: "display", value: "display" }).text)
      .toBe("display");
    expect(cells.resolveCellTextAlign(undefined)).toBe("left");
    expect(cells.resolveCellTextColor(undefined)).toBe("");
    expect(createGridRendererBorderOverlayKeysFromSession(session)).toEqual({
      borderEdgesKey: JSON.stringify(
        session.grid.getDocumentState().sheets["sheet-1"]?.borderEdges,
      ),
      filteredRowsKey: JSON.stringify(
        session.grid.getDocumentState().sheets["sheet-1"]?.filteredRows,
      ),
      hiddenColumnsKey: JSON.stringify(
        session.grid.getDocumentState().sheets["sheet-1"]?.hiddenColumns,
      ),
      hiddenRowsKey: JSON.stringify(
        session.grid.getDocumentState().sheets["sheet-1"]?.hiddenRows,
      ),
      mergesKey: JSON.stringify(
        session.grid.getDocumentState().sheets["sheet-1"]?.merges,
      ),
    });
    expect(renderKey.documentRevision).toBe(0);
    expect(renderKey.activeSheetId).toBe("sheet-1");
    expect(createGridRendererRenderKeyFromSession(session)).toBe(cells.renderKey);
  });

  it("reuses document-derived renderer sections across selection-only frames", () => {
    const session = createSession();
    const initialState = session.getState();
    const firstBorderKeys = createGridRendererBorderOverlayKeysFromSession(session);
    const firstTables = createGridRendererTablesFromSession(session).tables;

    session.getState = () => ({
      ...initialState,
      selection: {
        activeCell: { row: 5, col: 2 },
        ranges: [{
          start: { row: 5, col: 2 },
          end: { row: 5, col: 2 },
        }],
      },
    });

    expect(createGridRendererBorderOverlayKeysFromSession(session))
      .toBe(firstBorderKeys);
    expect(createGridRendererTablesFromSession(session).tables).toBe(firstTables);
  });

  it("reuses cell read models within one renderer frame", () => {
    const session = createSession();
    const getCellReadModel = session.grid.getCellReadModel.bind(session.grid);
    const getCellReadModels = session.grid.getCellReadModels.bind(session.grid);
    let cellReadCount = 0;
    let batchReadCount = 0;
    session.grid.getCellReadModel = (row, col, options) => {
      cellReadCount += 1;
      return getCellReadModel(row, col, options);
    };
    session.grid.getCellReadModels = (bounds, options) => {
      batchReadCount += 1;
      return getCellReadModels(bounds, options);
    };
    const cells = createGridRendererCellsSourceFromSession(session);
    const context = cells.reader.createReadContext();
    const bounds = {
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 1, col: 1 },
    };

    const first = cells.reader.getCellReadModels(bounds, { context });
    const cellReadsAfterBatch = cellReadCount;
    const second = cells.reader.getCellReadModels(bounds, { context });
    const cachedCell = cells.reader.getCellReadModel(0, 0, { context });

    expect(second).toBe(first);
    expect(cachedCell).toBe(first[0]);
    expect(batchReadCount).toBe(1);
    expect(cellReadCount).toBe(cellReadsAfterBatch);
  });

  it("reuses the document cell source across selection-only frames", () => {
    const session = createSession();
    let state = session.getState();
    let documentRevision = 1;
    let cellReadCount = 0;
    session.getState = () => state;
    session.grid.getDocumentRevision = () => documentRevision;
    session.grid.getCellReadModel = (row, col) => {
      cellReadCount += 1;
      return {
        bounds: {
          topLeft: { row, col },
          bottomRight: { row, col },
        },
        cell: undefined,
        isActive:
          state.selection.activeCell.row === row
          && state.selection.activeCell.col === col,
        isEditing: false,
        isSelected:
          state.selection.ranges.some((range) => (
            range.start.row === row
            && range.start.col === col
            && range.end.row === row
            && range.end.col === col
          )),
      };
    };
    session.grid.getCellReadModels = (bounds) => [
      session.grid.getCellReadModel(bounds.topLeft.row, bounds.topLeft.col),
    ];

    const firstSource = createGridRendererCellsSourceFromSession(session);
    const context = firstSource.reader.createReadContext();
    const first = firstSource.reader.getCellReadModel(4, 2, { context });
    expect(first).toMatchObject({ isActive: true, isSelected: true });

    state = {
      ...state,
      selection: {
        activeCell: { row: 4, col: 3 },
        ranges: [{
          start: { row: 4, col: 3 },
          end: { row: 4, col: 3 },
        }],
      },
    };
    const selectionSource = createGridRendererCellsSourceFromSession(session);
    const selected = selectionSource.reader.getCellReadModel(4, 2, { context });

    expect(selectionSource).toBe(firstSource);
    expect(selected).toBe(first);
    expect(cellReadCount).toBe(1);

    documentRevision += 1;
    const changedDocumentSource = createGridRendererCellsSourceFromSession(session);
    expect(changedDocumentSource).not.toBe(firstSource);
  });

  it("derives clipboard and formula-reference highlights from session data", () => {
    const activeReferenceHighlights = [createReferenceHighlight("B2")];
    const clipboard = {
      bounds: {
        topLeft: { row: 1, col: 1 },
        bottomRight: { row: 2, col: 2 },
      },
      sourceSheetId: "sheet-1",
    };
    const session = createSession({
      clipboard,
      clipboardMode: "copy",
      clipboardOverlayVisible: true,
      activeReferenceHighlights,
    });

    expect(createGridRendererClipboardFromSession(session)).toEqual({
      activeSheetId: "sheet-1",
      clipboard,
      clipboardMode: "copy",
      showClipboardOverlay: true,
    });
    expect(createGridRendererReferenceHighlightsFromSession(session)).toEqual({
      activeSheetName: "Sheet1",
      editingSheetName: "Sheet2",
      formulaRefs: activeReferenceHighlights,
    });
  });

  it("reads conditional-format reference highlights from the active session source", () => {
    const activeReferenceHighlights = [createReferenceHighlight("A1")];

    expect(createGridRendererReferenceHighlightsFromSession(createSession({
      activeReferenceHighlights,
    })).formulaRefs).toBe(activeReferenceHighlights);
  });

  it("derives the fill model and spill anchor from session data", () => {
    const session = createSession({
      cells: {
        "4:2": {
          input: "=A1:B3",
          spill: {
            anchor: { row: 2, col: 2 },
            kind: "child",
          },
          value: null,
        },
        "2:2": {
          input: "=A1:B3",
          spill: {
            height: 3,
            kind: "anchor",
            width: 2,
          },
          value: null,
        },
      },
      editingCell: { row: 5, col: 3 },
    });

    expect(createGridRendererFillFromSession(session)).toEqual({
      editingCell: { row: 5, col: 3 },
      selection,
      spillAnchor: {
        coord: { row: 2, col: 2 },
        state: {
          height: 3,
          width: 2,
        },
      },
    });
  });

  it("derives the active-sheet table model from session data", () => {
    const activeTable = createTable("table-1", "sheet-1");
    const inactiveTable = createTable("table-2", "sheet-2");

    expect(createGridRendererTablesFromSession(createSession({
      editingCell: { row: 5, col: 3 },
      tables: {
        [activeTable.id]: activeTable,
        [inactiveTable.id]: inactiveTable,
      },
    }))).toEqual({
      activeCell: selection.activeCell,
      activeSheetId: "sheet-1",
      editingCell: { row: 5, col: 3 },
      tables: [activeTable],
    });
  });

  it("uses the grid window transaction freeze when creating renderer input from session", () => {
    const layout = buildGridLayoutMetrics({
      cols: 5,
      defaultColumnWidth: 100,
      defaultRowHeight: 24,
      rows: 5,
    });
    const renderTransaction = buildGridRenderTransaction({
      chrome: {
        columnHeaderHeight: 24,
        rowHeaderWidth: 50,
      },
      freeze: {
        frozenColumns: 2,
        frozenRows: 1,
      },
      layout,
      viewport: {
        height: 200,
        scrollLeft: 0,
        scrollTop: 0,
        width: 400,
      },
    });

    const input = createGridRendererInputFromSession(createSession(), {
      gridWindow: {
        renderTransaction,
        visibleWindow: renderTransaction.cellPanes[0]!.window,
      },
      layout,
    });

    expect(input.freeze).toEqual(renderTransaction.freeze);
    expect(input.cells.cellSource.reader.createReadContext()).toBe(undefined);
  });

  it("caches page pagination across selection-only renderer frames", () => {
    const layout = buildGridLayoutMetrics({
      cols: 10,
      defaultColumnWidth: 100,
      defaultRowHeight: 24,
      rows: 100,
    });
    const renderTransaction = buildGridRenderTransaction({
      chrome: {
        columnHeaderHeight: 24,
        rowHeaderWidth: 50,
      },
      layout,
      viewport: {
        height: 300,
        scrollLeft: 0,
        scrollTop: 0,
        width: 500,
      },
    });
    const session = createSession();
    let state = session.getState();
    let documentRevision = 1;
    let printReadCount = 0;
    session.getState = () => state;
    session.grid.getDocumentRevision = () => documentRevision;
    session.printing = {
      getPageLayoutReadModel: () => {
        printReadCount += 1;
        return createPageLayoutReadModel();
      },
    };
    const options = {
      gridWindow: {
        renderTransaction,
        visibleWindow: renderTransaction.cellPanes[0]!.window,
      },
      layout,
      pageViewMode: "page-layout" as const,
    };

    const first = createGridRendererInputFromSession(session, options);
    state = {
      ...state,
      selection: {
        activeCell: { row: 8, col: 3 },
        ranges: [{
          start: { row: 8, col: 3 },
          end: { row: 8, col: 3 },
        }],
      },
    };
    const selectionFrame = createGridRendererInputFromSession(session, options);
    const previewFrame = createGridRendererInputFromSession(session, {
      ...options,
      pageViewMode: "page-break-preview",
    });

    expect(selectionFrame.pageLayout).toBe(first.pageLayout);
    expect(previewFrame.pageLayout.pages).toBe(first.pageLayout.pages);
    expect(printReadCount).toBe(1);

    documentRevision += 1;
    const documentFrame = createGridRendererInputFromSession(session, options);
    expect(documentFrame.pageLayout).not.toBe(first.pageLayout);
    expect(printReadCount).toBe(2);
  });

  it("derives freeze metrics and window input from the active sheet", () => {
    const layout = buildGridLayoutMetrics({
      cols: 5,
      defaultColumnWidth: 100,
      defaultRowHeight: 24,
      rows: 5,
    });
    const session = createSession({
      sheets: {
        "sheet-1": {
          ...createSheet("Sheet1"),
          frozenColumns: 2,
          frozenRows: 99,
        },
        "sheet-2": createSheet("Sheet2"),
      },
    });
    const chrome = {
      columnHeaderHeight: 24,
      rowHeaderWidth: 50,
    };

    expect(createGridRendererFreezeFromSession(session, layout)).toEqual({
      frozenColumns: 2,
      frozenRows: 4,
      height: 96,
      width: 200,
    });
    expect(createGridRendererWindowStateInputFromSession(session, {
      cols: 5,
      layout,
      rows: 5,
      splitPaneSheetId: "sheet-1",
    })).toMatchObject({
      activeSheetId: "sheet-1",
      chrome,
      cols: 5,
      freeze: {
        frozenColumns: 2,
        frozenRows: 4,
        height: 96,
        width: 200,
      },
      layout,
      rows: 5,
      splitPaneSheetId: "sheet-1",
    });
  });

  it("uses renderer window defaults and sync helpers", () => {
    const layout = buildGridLayoutMetrics({
      cols: 5,
      defaultColumnWidth: 100,
      defaultRowHeight: 24,
      rows: 5,
    });
    const input = createGridRendererWindowStateInputFromSession(createSession(), {
      cols: 5,
      layout,
      rows: 5,
    });
    let stateInput: unknown = null;
    const viewportRuntime = {
      syncWindowState: (nextStateInput: typeof input) => {
        stateInput = nextStateInput;
        return {
          model: {} as never,
          viewportControllerRevision: 3,
        };
      },
    };

    expect(input.chrome).toBe(DEFAULT_GRID_RENDER_SURFACE_CHROME);
    expect(input.overscan).toBe(DEFAULT_GRID_RENDER_WINDOW_OVERSCAN);
    expect(syncGridRendererWindowState(viewportRuntime, input)).toMatchObject({
      viewportControllerRevision: 3,
    });
    expect(stateInput).toBe(input);
  });

  it("derives filter header sheet overlays from the session visible columns", () => {
    const filterHeaderModels = [{
      bounds: {
        topLeft: { row: 0, col: 3 },
        bottomRight: { row: 10, col: 6 },
      },
      columns: [{
        col: 2,
        filtered: false,
        headerLabel: "Hidden",
        sorted: false,
      }, {
        col: 4,
        filtered: true,
        headerLabel: "Status",
        sorted: false,
      }, {
        col: 9,
        filtered: false,
        headerLabel: "Far",
        sorted: false,
      }],
      target: {
        kind: "range" as const,
        sheetId: "sheet-1",
      },
    }];
    const session = createSession({ filterHeaderModels });

    expect(createGridRendererSheetOverlaysFromSession(session, {
      renderTransaction: {
        freeze: {
          frozenColumns: 0,
        },
      } as never,
      visibleWindow: {
        colStart: 3,
        colEnd: 8,
      } as never,
    })).toEqual({
      cellEditor: null,
      dataValidationDropdown: null,
      filterHeader: {
        activeMenuSource: null,
        commands: expect.any(Object),
        headers: [{
          ...filterHeaderModels[0],
          columns: [{
            col: 4,
            filtered: true,
            headerLabel: "Status",
            sorted: false,
          }],
        }],
        menu: null,
      },
      outlineControls: {
        columnGroups: [],
        rowGroups: [],
      },
      pivotTable: null,
      sheetObjects: {
        chartViewModelByObjectId: {},
        objects: [],
        pivotChartReadModelByObjectId: {},
        selectedObjectId: null,
        slicerReadModelByObjectId: {},
      },
      tableTotalRow: {
        createCommandModel: expect.any(Function),
      },
    });
  });

  it("passes the session-owned PivotTable grid read model into sheet overlays", () => {
    let receivedQuery: unknown;
    const pivotTable = {
      bounds: {
        topLeft: { row: 1, col: 2 },
        bottomRight: { row: 4, col: 5 },
      },
      cells: [{
        coord: { row: 1, col: 2 },
        fieldId: "field-region",
        id: "cell-region",
        role: "rowFieldHeader" as const,
      }],
      filters: [{
        fieldId: "field-date",
        filterId: "filter-date",
        isActive: true,
        label: "Date",
      }],
      headers: [{
        coord: { row: 1, col: 2 },
        fieldId: "field-region",
        id: "header-region",
        label: "Region",
        role: "rowFieldHeader" as const,
      }],
      name: "PivotTable1",
      pivotTableId: "pivot-1",
      sheetId: "sheet-1",
    };
    const session = createSession({
      pivotTables: {
        getGridOverlayReadModel: (query) => {
          receivedQuery = query;
          return pivotTable;
        },
      },
    });

    expect(createGridRendererSheetOverlaysFromSession(session, {
      renderTransaction: {
        cellPanes: [{
          window: {
            rowStart: 2,
            rowEnd: 6,
            colStart: 3,
            colEnd: 7,
          },
        }],
        freeze: {
          frozenColumns: 0,
        },
      } as never,
      visibleWindow: {
        colStart: 0,
        colEnd: 8,
      } as never,
    }).pivotTable).toBe(pivotTable);
    expect(receivedQuery).toEqual({
      windows: [{
        topLeft: { row: 2, col: 3 },
        bottomRight: { row: 6, col: 7 },
      }],
    });
  });

  it("derives chart view models from session chart data and formatting semantics", () => {
    const objectId = "chart-1";
    const session = createSession({
      sheetObjects: {
        dispatchCommand: () => true,
        formatChartValue: (value, displayFormat) => `${displayFormat}:${value}`,
        getChartValueDisplayFormat: () => "#,##0.00",
        getPivotChartReadModel: () => ({
          fields: [{
            area: "axis",
            command: {
              kind: "activatePivotTable",
              pivotTableId: "pivot-table-1",
            },
            id: "axis:region",
            isFiltered: false,
            label: "Region",
          }],
          objectId,
          pivotTableId: "pivot-table-1",
          pivotTableName: "PivotTable1",
          sourceId: "pivot-source-1",
        }),
        getPivotSlicerReadModel: () => null,
        getReadModel: () => ({
          activeSheetId: "sheet-1",
          chartDataByObjectId: {
            [objectId]: {
              categories: ["Jan"],
              series: [{
                name: "Revenue",
                values: [1200],
              }],
              source: {
                kind: "range",
                orientation: "columns",
                range: {
                  start: { row: 0, col: 0 },
                  end: { row: 1, col: 1 },
                },
                sheetId: "sheet-1",
              },
            },
          },
          objects: [{
            anchor: {
              cell: { row: 0, col: 0 },
              height: 180,
              offsetX: 0,
              offsetY: 0,
              width: 320,
            },
            chart: {
              axes: {
                primaryValue: { numberFormat: "$0" },
              },
              source: {
                kind: "range",
                orientation: "columns",
                range: {
                  start: { row: 0, col: 0 },
                  end: { row: 1, col: 1 },
                },
                sheetId: "sheet-1",
              },
              type: "column",
            },
            id: objectId,
            kind: "chart",
            name: "Revenue",
            sheetId: "sheet-1",
            zIndex: 1,
          }],
          selectedObjectId: objectId,
        }),
      },
    });

    const overlays = createGridRendererSheetOverlaysFromSession(session, {
      renderTransaction: {
        freeze: { frozenColumns: 0 },
      } as never,
      visibleWindow: {
        colStart: 0,
        colEnd: 4,
      } as never,
    });

    expect(overlays.sheetObjects?.chartViewModelByObjectId?.[objectId])
      .toMatchObject({
        columnGroups: [{
          bars: [{
            dataLabelText: "#,##0.00:1200",
            value: 1200,
          }],
        }],
        kind: "column",
        status: "ready",
        valueAxis: {
          ticks: expect.arrayContaining([
            expect.objectContaining({ label: expect.stringContaining("$0:") }),
          ]),
        },
      });
    expect(overlays.sheetObjects?.pivotChartReadModelByObjectId?.[objectId])
      .toMatchObject({
        fields: [{ area: "axis", label: "Region" }],
        pivotTableId: "pivot-table-1",
      });
  });

  it("filters header overlays against the frozen and scrolled pane union", () => {
    const session = createSession({
      filterHeaderModels: [{
        bounds: {
          topLeft: { row: 0, col: 0 },
          bottomRight: { row: 10, col: 8 },
        },
        columns: [
          { col: 0, filtered: false, headerLabel: "Frozen", sorted: false },
          { col: 4, filtered: false, headerLabel: "Offscreen", sorted: false },
          { col: 5, filtered: false, headerLabel: "Visible", sorted: false },
        ],
        target: {
          kind: "range" as const,
          sheetId: "sheet-1",
        },
      }],
    });

    const sheetOverlays = createGridRendererSheetOverlaysFromSession(session, {
      renderTransaction: {
        freeze: {
          frozenColumns: 2,
        },
      } as never,
      visibleWindow: {
        colStart: 5,
        colEnd: 9,
      } as never,
    });

    expect(sheetOverlays.filterHeader.headers[0]?.columns).toEqual([
      { col: 0, filtered: false, headerLabel: "Frozen", sorted: false },
      { col: 5, filtered: false, headerLabel: "Visible", sorted: false },
    ]);
  });

  it("derives the active filter header menu model from the session source", () => {
    const filterHeaderMenuModel = {
      activeCriterion: { type: "equals", value: "Open" },
      options: [],
    };
    const target = {
      kind: "range" as const,
      sheetId: "sheet-1",
    };
    const session = createSession({
      activeFilterHeaderMenuSource: {
        col: 2,
        target,
      },
      filterHeaderMenuModel,
    });

    expect(createGridRendererSheetOverlaysFromSession(session, {
      renderTransaction: {
        freeze: {
          frozenColumns: 0,
        },
      } as never,
      visibleWindow: {
        colStart: 0,
        colEnd: 4,
      } as never,
    })).toMatchObject({
      filterHeader: {
        activeMenuSource: {
          col: 2,
          target,
        },
        menu: filterHeaderMenuModel,
      },
    });
    expect(session.lastFilterMenuInput).toEqual({
      col: 2,
      target,
    });
  });

  it("derives table total-row command models from the session", () => {
    const session = createSession();

    const sheetOverlays = createGridRendererSheetOverlaysFromSession(session, {
      renderTransaction: {
        freeze: {
          frozenColumns: 0,
        },
      } as never,
      visibleWindow: {
        colStart: 0,
        colEnd: 4,
      } as never,
    });
    const commands = sheetOverlays.tableTotalRow.createCommandModel?.("table-1", 2);

    expect(commands?.createSetTotalCommand("sum")).toEqual({
      kind: "setTableColumnTotal",
      tableId: "table-1",
      columnIndex: 2,
      totalFunction: "sum",
    });
    expect(commands?.dispatchCommand({
      kind: "setTableColumnTotal",
      tableId: "table-1",
      columnIndex: 2,
      totalFunction: "sum",
    })).toBe(true);
    expect(session.lastTableTotalRowCommandInput).toEqual({
      tableId: "table-1",
      columnIndex: 2,
    });
  });

  it("derives the visible cell-editor overlay source from the session", () => {
    const editingCell = { row: 1, col: 1 };
    const cell: CellData = {
      input: "42",
      value: { kind: "number", value: 42 },
      format: { bold: true },
    };
    const session = createSession({
      activeSheetId: "sheet-1",
      argumentSeparator: ";",
      cells: {
        "1:1": cell,
      },
      editingCell,
      editingSheetId: "sheet-1",
      formulaAssistState: {
        autocompleteIndex: 1,
        signatureOptionIndex: 0,
      },
      formulaAutocompleteResult: createFormulaAutocompleteResult(),
      formulaRefs: [{
        cells: [{ row: 0, col: 0 }],
        color: "#2563eb",
        end: 3,
        label: "A1",
        start: 1,
      }],
      formulaRefTextSegments: [
        { text: "=" },
        { text: "A1", color: "#2563eb" },
      ],
      formulaSignatureHelpResult: createFormulaSignatureHelpResult(),
    });

    expect(createGridRendererCellEditorOverlayFromSession(session)).toEqual({
      bounds: {
        topLeft: { row: 1, col: 1 },
        bottomRight: { row: 1, col: 2 },
      },
      cell,
      editingCell,
      formulaAssist: {
        argumentSeparator: ";",
        autocomplete: {
          activeIndex: 1,
          result: createFormulaAutocompleteResult(),
        },
        refTextSegments: [
          { text: "=" },
          { text: "A1", color: "#2563eb" },
        ],
        signatureHelp: {
          activeOptionIndex: 0,
          result: createFormulaSignatureHelpResult(),
        },
      },
      sheetId: "sheet-1",
    });
    expect(createGridRendererCellEditorOverlayFromSession(createSession({
      activeSheetId: "sheet-1",
      editingCell,
      editingSheetId: "sheet-2",
    }))).toBeNull();
  });

  it("derives filter header menu commands from the session", () => {
    const session = createSession();
    const sheetOverlays = createGridRendererSheetOverlaysFromSession(session, {
      renderTransaction: {
        freeze: {
          frozenColumns: 0,
        },
      } as never,
      visibleWindow: {
        colStart: 0,
        colEnd: 4,
      } as never,
    });
    const target = {
      kind: "range" as const,
      sheetId: "sheet-1",
    };
    const button = {
      col: 2,
      filtered: false,
      headerLabel: "Status",
      id: "filter-header-button:range:sheet-1:2",
      kind: "filter-header-button" as const,
      rect: {
        height: 18,
        left: 0,
        top: 0,
        width: 18,
      },
      sorted: false,
      target,
      targetKey: "range:sheet-1",
    };

    sheetOverlays.filterHeader.commands?.openMenuForButton(button);
    expect(session.getLastActiveFilterHeaderMenuSource()).toEqual({
      col: 2,
      target,
    });

    sheetOverlays.filterHeader.commands?.toggleMenuForButton(button);
    expect(session.getLastActiveFilterHeaderMenuSource()).toBeNull();

    sheetOverlays.filterHeader.commands?.toggleMenuForButton(button);
    expect(session.getLastActiveFilterHeaderMenuSource()).toEqual({
      col: 2,
      target,
    });

    sheetOverlays.filterHeader.commands?.closeMenu();
    expect(session.getLastActiveFilterHeaderMenuSource()).toBeNull();

    const command = {
      kind: "clearFilterColumn",
      col: 2,
      filterTarget: target,
    };
    expect(
      sheetOverlays.filterHeader.commands?.dispatchCommand(command),
    ).toBe(true);
    expect(session.lastFilterHeaderMenuCommand).toBe(command);
  });
});

function createSession({
  activeReferenceHighlights = [],
  activeFilterHeaderMenuSource = null,
  activeSheetId = "sheet-1",
  argumentSeparator = ",",
  cells = {},
  clipboard = null,
  clipboardMode = null,
  clipboardOverlayVisible = false,
  editingCell = null,
  editingSheetId = "sheet-2",
  filterHeaderMenuModel = null,
  filterHeaderModels = [],
  formulaAssistState = {
    autocompleteIndex: -1,
    signatureOptionIndex: -1,
  },
  formulaAutocompleteResult = null,
  formulaRefs = [],
  formulaRefTextSegments = [],
  formulaSignatureHelpResult = null,
  pivotTables,
  sheets = {
    "sheet-1": createSheet("Sheet1"),
    "sheet-2": createSheet("Sheet2"),
  },
  sheetObjects,
  tables = {},
}: {
  activeReferenceHighlights?: ReturnType<typeof createReferenceHighlight>[];
  activeFilterHeaderMenuSource?: {
    col: number;
    target: {
      kind: "range";
      sheetId: string;
    };
  } | null;
  activeSheetId?: string;
  argumentSeparator?: string;
  cells?: Record<string, CellData>;
  clipboard?: {
    bounds: {
      topLeft: CellCoord;
      bottomRight: CellCoord;
    };
    sourceSheetId: string;
  } | null;
  clipboardMode?: "copy" | "cut" | null;
  clipboardOverlayVisible?: boolean;
  editingCell?: CellCoord | null;
  editingSheetId?: string | null;
  filterHeaderMenuModel?: unknown;
  filterHeaderModels?: ReturnType<typeof createFilterHeaderModel>[];
  formulaAssistState?: {
    autocompleteIndex: number;
    signatureOptionIndex: number;
  };
  formulaAutocompleteResult?: FormulaAutocompleteResult | null;
  formulaRefs?: FormulaRef[];
  formulaRefTextSegments?: GridCellEditorFormulaRefTextSegment[];
  formulaSignatureHelpResult?: FormulaSignatureHelpResult | null;
  pivotTables?: GridRendererSession["pivotTables"];
  sheets?: Record<string, Worksheet>;
  sheetObjects?: GridRendererSession["sheetObjects"];
  tables?: Record<string, SpreadsheetTable>;
} = {}): GridRendererSessionWithCells<CanvasCellSourceReadModel, undefined> & {
  getLastActiveFilterHeaderMenuSource:
    () => GridRendererSessionFilterHeaderMenuInput | null;
  lastFilterMenuInput: {
    col: number;
    target: unknown;
  } | null;
  lastFilterHeaderMenuCommand: unknown;
  lastTableTotalRowCommandInput: {
    columnIndex: number;
    tableId: string;
  } | null;
} {
  let lastActiveFilterHeaderMenuSource:
    GridRendererSessionFilterHeaderMenuInput | null =
      activeFilterHeaderMenuSource;

  const testSession: GridRendererSessionWithCells<CanvasCellSourceReadModel, undefined> & {
    getLastActiveFilterHeaderMenuSource:
      () => GridRendererSessionFilterHeaderMenuInput | null;
    lastFilterMenuInput: {
      col: number;
      target: unknown;
    } | null;
    lastFilterHeaderMenuCommand: unknown;
    lastTableTotalRowCommandInput: {
      columnIndex: number;
      tableId: string;
    } | null;
  } = {
    getLastActiveFilterHeaderMenuSource: () => lastActiveFilterHeaderMenuSource,
    lastFilterHeaderMenuCommand: null,
    lastFilterMenuInput: null,
    lastTableTotalRowCommandInput: null,
    clipboard: {
      copy: () => undefined,
      copySelectionAsTSV: () => "",
      cut: () => undefined,
      getMimeType: () => "application/x-msheet-test",
      getPayload: () => null,
      paste: () => ({ ok: true }),
      pastePayload: () => ({ ok: true }),
      pasteText: () => ({ ok: true }),
    },
    editor: {
      doubleClickCell: () => true,
      getFormulaArgumentSeparator: () => argumentSeparator,
      getFormulaAssistState: () => formulaAssistState,
      getFormulaAutocompleteResult: () => formulaAutocompleteResult,
      getFormulaRefs: () => formulaRefs,
      getFormulaRefTextSegments: () => formulaRefTextSegments,
      getFormulaSignatureHelpResult: () => formulaSignatureHelpResult,
      isFormulaMode: () => false,
      resolveFormulaSignatureOptionIndex: (_help, preferredIndex = -1) =>
        preferredIndex >= 0 ? preferredIndex : null,
    },
    filters: {
      clearActiveHeaderMenuSource: () => {
        lastActiveFilterHeaderMenuSource = null;
      },
      dispatchHeaderMenuCommand(command) {
        testSession.lastFilterHeaderMenuCommand = command;
        return true;
      },
      getActiveHeaderMenuSource: () => lastActiveFilterHeaderMenuSource,
      getHeaderModels() {
        return filterHeaderModels;
      },
      getTargetHeaderMenuModel(target, col) {
        testSession.lastFilterMenuInput = { col, target };
        return filterHeaderMenuModel;
      },
      setActiveHeaderMenuSource: (source) => {
        lastActiveFilterHeaderMenuSource = source;
      },
    },
    grid: {
      getActiveReferenceHighlights: () => activeReferenceHighlights,
      createCellDisplayResolver: () => (cell) => ({
        text: cell?.input ?? "",
      }),
      createCellReadContext: () => undefined,
      getCellDisplayTextAlign: () => "left",
      getCellDisplayTextColor: () => "",
      getDisplaySettings: () => ({
        dateOrderPreference: "browser",
        decimalSeparator: ".",
        functionLanguage: "en",
        locale: "en-US",
        thousandsSeparator: ",",
      }),
      getDocumentState: () => ({
        sheets,
        tables,
      }),
      getDocumentRevision: () => 0,
      getCellReadModel: (row, col, options) => {
        const sheet = sheets[options?.sheetId ?? activeSheetId];
        const cell = cells[`${row}:${col}`] ?? sheet?.cells[`${row}:${col}`];
        const merge = Object.values(sheet?.merges ?? {}).find((candidate) =>
          row >= candidate.start.row
          && row <= candidate.end.row
          && col >= candidate.start.col
          && col <= candidate.end.col
        );

        return {
          bounds: merge
            ? {
                topLeft: { ...merge.start },
                bottomRight: { ...merge.end },
              }
            : {
                topLeft: { row, col },
                bottomRight: { row, col },
              },
          cell,
          isActive: row === selection.activeCell.row && col === selection.activeCell.col,
          isEditing: editingCell?.row === row && editingCell.col === col,
          isSelected: false,
        };
      },
      getCellReadModels(bounds, options) {
        const models = [];
        for (let row = bounds.topLeft.row; row <= bounds.bottomRight.row; row += 1) {
          for (let col = bounds.topLeft.col; col <= bounds.bottomRight.col; col += 1) {
            models.push(this.getCellReadModel(row, col, options));
          }
        }
        return models;
      },
      getGridSize: () => ({ cols: 4, rows: 4 }),
      getStoredCellData: (row, col) => cells[`${row}:${col}`],
    },
    getState: () => ({
      activeSheetId,
      clipboard,
      clipboardMode,
      clipboardOverlayVisible,
      editorSelectionEnd: 0,
      editorSelectionStart: 0,
      editingCell,
      editingSheetId,
      selection,
    }),
    ...(pivotTables ? { pivotTables } : {}),
    selection: {
      autofillTo: () => undefined,
      extendColumnHeaderSelection: () => true,
      extendRowHeaderSelection: () => true,
      getAutofillPlan: () => null,
      getFocusCell: () => selection.activeCell,
      prepareBodyContextMenuSelection: () => true,
      prepareColumnHeaderContextMenuSelection: () => true,
      prepareRowHeaderContextMenuSelection: () => true,
      selectAllHeaders: () => true,
      selectColumnHeader: () => true,
      selectRowHeader: () => true,
      selectTableRange: () => true,
    },
    ...(sheetObjects ? { sheetObjects } : {}),
    structural: {
      setColumnWidth: () => undefined,
      setRowHeight: () => undefined,
    },
    tables: {
      createSetColumnTotalCommand(tableId, columnIndex, totalFunction) {
        testSession.lastTableTotalRowCommandInput = { tableId, columnIndex };
        return {
          kind: "setTableColumnTotal",
          tableId,
          columnIndex,
          totalFunction,
        };
      },
      dispatchTotalRowCommand: () => true,
      resize: () => null,
    },
  };
  return testSession;
}

function createFilterHeaderModel() {
  return {
    bounds: {
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 10, col: 0 },
    },
    columns: [{
      col: 0,
      filtered: false,
      headerLabel: "Name",
      sorted: false,
    }],
    target: {
      kind: "range" as const,
      sheetId: "sheet-1",
    },
  };
}

function createSheet(name: string): Worksheet {
  return {
    id: name.toLowerCase(),
    name,
    cells: {
      "0:0": { input: "100", value: { kind: "number", value: 100 } },
    },
    conditionalFormats: [{
      condition: {
        operator: "greaterThan",
        type: "cellValue",
        value: 1,
      },
      format: { bold: true },
      id: "rule-1",
      priority: 1,
      ranges: [{
        start: { row: 0, col: 0 },
        end: { row: 0, col: 0 },
      }],
    }],
    merges: {
      "1:1": {
        start: { row: 1, col: 1 },
        end: { row: 1, col: 2 },
      },
    },
    borderEdges: {
      "0:0:right": {
        start: {
          order: 0,
          style: {
            color: "#111111",
            lineStyle: "solid",
            width: 1,
          },
        },
      },
    },
    columnWidths: {},
    filteredRows: { 4: true },
    hiddenColumns: { 3: true },
    hiddenRows: { 5: true },
    rowHeights: {},
  };
}

function createTable(
  id: string,
  sheetId: string,
): SpreadsheetTable {
  return {
    columns: [],
    hasHeaders: true,
    id,
    name: id,
    range: {
      start: { row: 1, col: 1 },
      end: { row: 4, col: 3 },
    },
    sheetId,
  };
}

function createReferenceHighlight(label: string) {
  return {
    start: 0,
    end: label.length,
    label,
    color: "#2563eb",
    cells: [{ row: 0, col: 0 }],
  };
}

function createPageLayoutReadModel(): SpreadsheetPageLayoutReadModel {
  return {
    sheetId: "sheet-1",
    settings: {
      orientation: "portrait",
      paperSize: { kind: "preset", id: "a4" },
      margins: { kind: "preset", id: "normal" },
      scaling: { kind: "actual" },
      printGridlines: false,
      printHeadings: false,
    },
    regions: [{
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 99, col: 9 },
    }],
    columnWidths: {},
    rowHeights: {},
    hiddenColumns: {},
    hiddenRows: {},
    filteredRows: {},
    rowLimit: 100,
    columnLimit: 10,
  };
}

function createFormulaAutocompleteResult(): FormulaAutocompleteResult {
  return {
    query: "S",
    replaceStart: 1,
    replaceEnd: 2,
    suggestions: [
      {
        detail: "SUM(number1, [number2], ...)",
        key: "function:SUM",
        kind: "function",
        label: "SUM",
      },
      {
        detail: "SUBTOTAL(function_num, ref1, ...)",
        key: "function:SUBTOTAL",
        kind: "function",
        label: "SUBTOTAL",
      },
    ],
  };
}

function createFormulaSignatureHelpResult(): FormulaSignatureHelpResult {
  return {
    activeParameterIndex: 0,
    argumentEnd: 5,
    argumentIndex: 0,
    argumentStart: 4,
    functionId: "SUM",
    signature: {
      displayName: "SUM",
      functionId: "SUM",
      parameters: [{
        id: "number1",
        label: "number1",
        optional: false,
        options: [{
          label: "All values",
          value: "all",
        }],
      }],
      repeatableParameterStart: null,
    },
    sourceName: "SUM",
  };
}
