import { describe, expect, it } from "vitest";
import {
  createGridRendererRenderKey,
  selectGridRendererStoreAdapter,
  type SelectGridRendererStoreAdapterInput,
} from "../grid-renderer-store-adapter";
import {
  selectGridRendererStoreInput,
  type GridRendererStoreSelectorState,
} from "../grid-renderer-store-input-selector";
import {
  selectGridRendererSessionSnapshot,
  type GridRendererSessionSnapshotSelectorState,
} from "../use-grid-renderer-session-snapshot";
import type { GridRendererCellReader } from "../grid-renderer-cell-source";
import type {
  FormulaRef,
  SelectionState,
  SpreadsheetTable,
} from "../spreadsheet-ui-session";
import type { SpreadsheetStore } from "../../store/spreadsheet-store-types";

const selection: SelectionState = {
  activeCell: { row: 1, col: 1 },
  ranges: [{
    start: { row: 1, col: 1 },
    end: { row: 2, col: 2 },
  }],
};

const reader = {} as GridRendererCellReader;

describe("grid renderer store adapter", () => {
  it("builds renderer input pieces from store-shaped input", () => {
    const activeTable = createTable("table-1", "Revenue", "sheet-1");
    const otherSheetTable = createTable("table-2", "Ignored", "sheet-2");
    const conditionalFormatRefs = [createFormulaRef("A1")];
    const input = createInput({
      conditionalFormatInputRefs: conditionalFormatRefs,
      spreadsheetTables: {
        [activeTable.id]: activeTable,
        [otherSheetTable.id]: otherSheetTable,
      },
    });

    const rendererParts = selectGridRendererStoreAdapter(input, { reader });
    const renderKey = JSON.parse(rendererParts.cells.renderKey);

    expect(rendererParts.cells.reader).toBe(reader);
    expect(rendererParts.cells.displaySettings).toEqual({
      dateOrderPreference: "browser",
      decimalSeparator: ".",
      functionLanguage: "en",
      locale: "en-US",
      thousandsSeparator: ",",
    });
    expect(rendererParts.borderOverlayKeys).toEqual({
      borderEdgesKey: JSON.stringify(input.activeSheet?.borderEdges),
      filteredRowsKey: JSON.stringify(input.activeSheet?.filteredRows),
      hiddenColumnsKey: JSON.stringify(input.activeSheet?.hiddenColumns),
      hiddenRowsKey: JSON.stringify(input.activeSheet?.hiddenRows),
      mergesKey: JSON.stringify(input.activeSheet?.merges),
    });
    expect(rendererParts.clipboard).toEqual({
      activeSheetId: "sheet-1",
      clipboard: null,
      clipboardMode: null,
      showClipboardOverlay: false,
    });
    expect(rendererParts.fill).toEqual({
      editingCell: { row: 4, col: 3 },
      selection,
      spillAnchor: null,
    });
    expect(rendererParts.headers).toBe(selection);
    expect(rendererParts.referenceHighlights).toEqual({
      activeSheetName: "Sheet1",
      editingSheetName: "Sheet2",
      formulaRefs: conditionalFormatRefs,
    });
    expect(rendererParts.tables).toEqual({
      activeCell: selection.activeCell,
      activeSheetId: "sheet-1",
      editingCell: { row: 4, col: 3 },
      tables: [activeTable],
    });
    expect(renderKey.tables).toEqual([{
      id: activeTable.id,
      name: activeTable.name,
      range: activeTable.range,
      hasHeaders: activeTable.hasHeaders,
    }]);
    expect(renderKey.cells).toEqual(input.activeSheet?.cells);
    expect(renderKey.conditionalFormats).toEqual(
      input.activeSheet?.conditionalFormats,
    );
    expect(renderKey.merges).toEqual(input.activeSheet?.merges);
  });

  it("prefers live formula refs over conditional-format refs", () => {
    const cellFormulaRefs = [createFormulaRef("B2")];
    const conditionalFormatInputRefs = [createFormulaRef("C3")];

    const rendererParts = selectGridRendererStoreAdapter(
      createInput({
        cellFormulaRefs,
        conditionalFormatInputRefs,
      }),
      { reader },
    );

    expect(rendererParts.referenceHighlights.formulaRefs).toBe(cellFormulaRefs);
  });

  it("keeps render-key table payload scoped to the active sheet", () => {
    const activeTable = createTable("table-1", "Active", "sheet-1");
    const otherSheetTable = createTable("table-2", "Other", "sheet-2");

    const key = createGridRendererRenderKey({
      activeSheet: createSheet("Sheet1"),
      activeSheetId: "sheet-1",
      editingCell: null,
      editingSheetId: null,
      selection,
      spreadsheetTables: {
        [activeTable.id]: activeTable,
        [otherSheetTable.id]: otherSheetTable,
      },
    });

    expect(JSON.parse(key).tables).toEqual([{
      id: activeTable.id,
      name: activeTable.name,
      range: activeTable.range,
      hasHeaders: activeTable.hasHeaders,
    }]);
  });

  it("selects raw renderer input from store-shaped state", () => {
    const activeSheet = createSheet("Sheet1");
    const otherSheet = createSheet("Sheet2");
    const table = createTable("table-1", "Revenue", "sheet-1");
    const storeState: GridRendererStoreSelectorState = {
      activeSheetId: "sheet-1",
      clipboard: null,
      clipboardMode: null,
      conditionalFormatInputRefs: [createFormulaRef("A1")],
      dateOrderPreference: "browser",
      decimalSeparator: ".",
      editingCell: { row: 3, col: 2 },
      editingSheetId: "sheet-2",
      functionLanguage: "en",
      locale: "en-US",
      selection,
      sheets: {
        "sheet-1": activeSheet,
        "sheet-2": otherSheet,
      },
      showClipboardOverlay: true,
      tables: {
        [table.id]: table,
      },
      thousandsSeparator: ",",
    };

    expect(selectGridRendererStoreInput(storeState)).toEqual({
      activeSheet,
      activeSheetId: "sheet-1",
      clipboard: null,
      clipboardMode: null,
      conditionalFormatInputRefs: storeState.conditionalFormatInputRefs,
      dateOrderPreference: "browser",
      decimalSeparator: ".",
      editingCell: { row: 3, col: 2 },
      editingSheetId: "sheet-2",
      functionLanguage: "en",
      locale: "en-US",
      selection,
      sheets: storeState.sheets,
      showClipboardOverlay: true,
      spreadsheetTables: storeState.tables,
      thousandsSeparator: ",",
    });
  });

  it("selects a canonical renderer session snapshot from store-shaped state", () => {
    const table = createTable("table-1", "Revenue", "sheet-1");
    const storeState: GridRendererSessionSnapshotSelectorState = {
      activeSheetId: "sheet-1",
      editingCell: { row: 3, col: 2 },
      selection,
      tables: {
        [table.id]: table,
      },
    };

    expect(selectGridRendererSessionSnapshot(storeState)).toEqual({
      activeSheetId: "sheet-1",
      editingCell: { row: 3, col: 2 },
      selection,
      tables: {
        [table.id]: table,
      },
    });
  });
});

function createInput(
  overrides: Partial<SelectGridRendererStoreAdapterInput> = {},
): SelectGridRendererStoreAdapterInput {
  return {
    activeSheet: createSheet("Sheet1"),
    activeSheetId: "sheet-1",
    cellFormulaRefs: [],
    clipboard: null,
    clipboardMode: null,
    conditionalFormatInputRefs: [],
    dateOrderPreference: "browser",
    decimalSeparator: ".",
    editingCell: { row: 4, col: 3 },
    editingSheetId: "sheet-2",
    functionLanguage: "en",
    locale: "en-US",
    selection,
    sheets: {
      "sheet-1": createSheet("Sheet1"),
      "sheet-2": createSheet("Sheet2"),
    },
    showClipboardOverlay: false,
    spillAnchor: null,
    spreadsheetTables: {},
    thousandsSeparator: ",",
    ...overrides,
  };
}

function createSheet(name: string): SpreadsheetStore["sheets"][string] {
  return {
    name,
    cells: {
      "0:0": { input: "100", value: 100 },
    },
    conditionalFormats: [{ id: "rule-1" }],
    merges: {
      "1:1": {
        topLeft: { row: 1, col: 1 },
        bottomRight: { row: 1, col: 2 },
      },
    },
    borderEdges: {
      "0:0:right": {
        color: "#111111",
        lineStyle: "solid",
        width: 1,
      },
    },
    filteredRows: { 4: true },
    hiddenColumns: { 3: true },
    hiddenRows: { 5: true },
  } as unknown as SpreadsheetStore["sheets"][string];
}

function createTable(
  id: string,
  name: string,
  sheetId: string,
): SpreadsheetTable {
  return {
    id,
    name,
    sheetId,
    range: {
      start: { row: 1, col: 1 },
      end: { row: 4, col: 3 },
    },
    hasHeaders: true,
    columns: [],
  };
}

function createFormulaRef(label: string): FormulaRef {
  return {
    start: 0,
    end: label.length,
    label,
    color: "#2563eb",
    cells: [{ row: 0, col: 0 }],
  };
}
