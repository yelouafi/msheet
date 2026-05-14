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
    const formulaRefs = [createReferenceHighlight("B2")];
    const conditionalFormatInputRefs = [createReferenceHighlight("C3")];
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
      conditionalFormatInputRefs,
      formulaRefs,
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
      formulaRefs,
    });
  });

  it("falls back to conditional-format refs when there are no live formula refs", () => {
    const conditionalFormatInputRefs = [createReferenceHighlight("A1")];

    expect(createGridRendererReferenceHighlightsFromSession(createSession({
      conditionalFormatInputRefs,
      formulaRefs: [],
    })).formulaRefs).toBe(conditionalFormatInputRefs);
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
});

function createSession({
  activeSheetId = "sheet-1",
  cells = {},
  clipboard = null,
  clipboardMode = null,
  clipboardOverlayVisible = false,
  conditionalFormatInputRefs = [],
  editingCell = null,
  editingSheetId = "sheet-2",
  formulaRefs = [],
  sheets = {
    "sheet-1": createSheet("Sheet1"),
    "sheet-2": createSheet("Sheet2"),
  },
  tables = {},
}: {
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
  conditionalFormatInputRefs?: ReturnType<typeof createReferenceHighlight>[];
  editingCell?: CellCoord | null;
  editingSheetId?: string | null;
  formulaRefs?: ReturnType<typeof createReferenceHighlight>[];
  sheets?: Record<string, Worksheet>;
  tables?: Record<string, SpreadsheetTable>;
} = {}): GridRendererSession {
  return {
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
    getFormulaRefs: () => formulaRefs,
    getRendererUiState: () => ({
      conditionalFormatInputRefs,
    }),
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
