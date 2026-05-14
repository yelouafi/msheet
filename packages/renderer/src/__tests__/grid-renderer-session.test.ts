import { describe, expect, it } from "vitest";
import type {
  CellCoord,
  CellData,
  SelectionState,
  SpreadsheetTable,
  Worksheet,
} from "@msheet/core/types";
import {
  createGridRendererBorderOverlayKeysFromSession,
  createGridRendererCellsSourceFromSession,
  createGridRendererClipboardFromSession,
  createGridRendererFillFromSession,
  createGridRendererReferenceHighlightsFromSession,
  createGridRendererRenderKeyFromSession,
  createGridRendererSheetOverlaysFromSession,
  createGridRendererTablesFromSession,
  type GridRendererSession,
} from "../grid-renderer-session";

const selection: SelectionState = {
  activeCell: { row: 4, col: 2 },
  ranges: [{
    start: { row: 4, col: 2 },
    end: { row: 4, col: 2 },
  }],
};

describe("grid renderer session", () => {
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
    const cells = createGridRendererCellsSourceFromSession(session, reader);
    const renderKey = JSON.parse(cells.renderKey);

    expect(cells.displaySettings).toEqual({
      dateOrderPreference: "browser",
      decimalSeparator: ".",
      functionLanguage: "en",
      locale: "en-US",
      thousandsSeparator: ",",
    });
    expect(cells.reader).toBe(reader);
    expect(createGridRendererBorderOverlayKeysFromSession(session)).toEqual({
      borderEdgesKey: JSON.stringify(session.getDocumentState().sheets["sheet-1"]?.borderEdges),
      filteredRowsKey: JSON.stringify(session.getDocumentState().sheets["sheet-1"]?.filteredRows),
      hiddenColumnsKey: JSON.stringify(session.getDocumentState().sheets["sheet-1"]?.hiddenColumns),
      hiddenRowsKey: JSON.stringify(session.getDocumentState().sheets["sheet-1"]?.hiddenRows),
      mergesKey: JSON.stringify(session.getDocumentState().sheets["sheet-1"]?.merges),
    });
    expect(renderKey.tables).toEqual([{
      id: activeTable.id,
      name: activeTable.name,
      range: activeTable.range,
      hasHeaders: activeTable.hasHeaders,
    }]);
    expect(renderKey.cells).toEqual(session.getDocumentState().sheets["sheet-1"]?.cells);
    expect(renderKey.conditionalFormats).toEqual(
      session.getDocumentState().sheets["sheet-1"]?.conditionalFormats,
    );
    expect(renderKey.merges).toEqual(session.getDocumentState().sheets["sheet-1"]?.merges);
    expect(createGridRendererRenderKeyFromSession(session)).toBe(cells.renderKey);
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

  it("derives filter header sheet overlays from the session visible columns", () => {
    const filterHeaderModels = [{
      bounds: {
        topLeft: { row: 0, col: 3 },
        bottomRight: { row: 10, col: 6 },
      },
      columns: [{
        col: 4,
        filtered: true,
        headerLabel: "Status",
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
      createTableTotalRowCommandModel: expect.any(Function),
      filterHeaderMenu: null,
      filterHeaders: filterHeaderModels,
    });
    expect(session.lastFilterHeaderWindow).toEqual({
      visibleColStart: 3,
      visibleColEnd: 8,
    });
  });

  it("includes frozen columns when deriving filter header sheet overlays", () => {
    const session = createSession();

    createGridRendererSheetOverlaysFromSession(session, {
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

    expect(session.lastFilterHeaderWindow).toEqual({
      visibleColStart: 0,
      visibleColEnd: 9,
    });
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
    }, "(Blanks)")).toMatchObject({
      filterHeaderMenu: filterHeaderMenuModel,
    });
    expect(session.lastFilterMenuInput).toEqual({
      blanksLabel: "(Blanks)",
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
    const commands = sheetOverlays.createTableTotalRowCommandModel?.("table-1", 2);

    expect(commands?.createSetTotalCommand("sum")).toEqual({
      kind: "setTableColumnTotal",
      tableId: "table-1",
      columnIndex: 2,
      totalFunction: "sum",
    });
    expect(session.lastTableTotalRowCommandInput).toEqual({
      tableId: "table-1",
      columnIndex: 2,
    });
  });
});

function createSession({
  activeReferenceHighlights = [],
  activeFilterHeaderMenuSource = null,
  activeSheetId = "sheet-1",
  cells = {},
  clipboard = null,
  clipboardMode = null,
  clipboardOverlayVisible = false,
  editingCell = null,
  editingSheetId = "sheet-2",
  filterHeaderMenuModel = null,
  filterHeaderModels = [],
  sheets = {
    "sheet-1": createSheet("Sheet1"),
    "sheet-2": createSheet("Sheet2"),
  },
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
  sheets?: Record<string, Worksheet>;
  tables?: Record<string, SpreadsheetTable>;
} = {}): GridRendererSession & {
  lastFilterHeaderWindow: {
    visibleColStart: number;
    visibleColEnd: number;
  } | null;
  lastFilterMenuInput: {
    blanksLabel: string | undefined;
    col: number;
    target: unknown;
  } | null;
  lastTableTotalRowCommandInput: {
    columnIndex: number;
    tableId: string;
  } | null;
} {
  return {
    lastFilterHeaderWindow: null,
    lastFilterMenuInput: null,
    lastTableTotalRowCommandInput: null,
    getActiveReferenceHighlights: () => activeReferenceHighlights,
    getActiveFilterHeaderMenuSource: () => activeFilterHeaderMenuSource,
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
    getFilterHeaderModels(visibleColStart, visibleColEnd) {
      this.lastFilterHeaderWindow = { visibleColStart, visibleColEnd };
      return filterHeaderModels;
    },
    getFilterTargetHeaderMenuModel(target, col, _resolveDisplayText, blanksLabel) {
      this.lastFilterMenuInput = { blanksLabel, col, target };
      return filterHeaderMenuModel;
    },
    getTableTotalRowCommandModel(tableId, columnIndex) {
      this.lastTableTotalRowCommandInput = { tableId, columnIndex };
      return {
        createSetTotalCommand: (totalFunction) => ({
          kind: "setTableColumnTotal",
          tableId,
          columnIndex,
          totalFunction,
        }),
      };
    },
    getState: () => ({
      activeSheetId,
      clipboard,
      clipboardMode,
      clipboardOverlayVisible,
      editingCell,
      editingSheetId,
      selection,
    }),
    getStoredCellData: (row, col) => cells[`${row}:${col}`],
  };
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

const reader = {
  createReadContext: () => undefined,
  getCellReadModel: () => ({
    bounds: {
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 0, col: 0 },
    },
    cell: undefined,
    isActive: false,
    isEditing: false,
    isSelected: false,
  }),
  getCellReadModels: () => [],
};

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
