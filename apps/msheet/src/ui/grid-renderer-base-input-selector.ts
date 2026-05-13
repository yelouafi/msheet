import type { SelectionSpillAnchor } from "../store/fill-handle-selectors";
import type { SpreadsheetStore } from "../store/spreadsheet-store-types";
import type {
  GridRendererCellReader,
  GridRendererCellsSource,
  GridRendererDisplaySettings,
} from "./grid-renderer-cell-source";
import type {
  GridFrameFillModel,
  GridFrameReferenceHighlightModel,
  GridRendererInputClipboardInput,
  GridRendererInputHeaders,
  GridRendererInputOverlays,
  GridRendererInputTables,
} from "./spreadsheet-ui-renderer";

export interface GridRendererBaseInput {
  borderOverlayKeys: GridRendererInputOverlays["borderOverlayKeys"];
  cells: GridRendererCellsSource;
  clipboard: GridRendererInputClipboardInput;
  fill: GridFrameFillModel;
  headers: GridRendererInputHeaders;
  referenceHighlights: GridFrameReferenceHighlightModel;
  tables: GridRendererInputTables;
}

export interface SelectGridRendererBaseInput {
  activeSheet: SpreadsheetStore["sheets"][string] | undefined;
  activeSheetId: SpreadsheetStore["activeSheetId"];
  cellFormulaRefs: SpreadsheetStore["conditionalFormatInputRefs"];
  clipboard: SpreadsheetStore["clipboard"];
  clipboardMode: SpreadsheetStore["clipboardMode"];
  conditionalFormatInputRefs: SpreadsheetStore["conditionalFormatInputRefs"];
  dateOrderPreference: SpreadsheetStore["dateOrderPreference"];
  decimalSeparator: SpreadsheetStore["decimalSeparator"];
  editingCell: SpreadsheetStore["editingCell"];
  editingSheetId: SpreadsheetStore["editingSheetId"];
  functionLanguage: SpreadsheetStore["functionLanguage"];
  locale: SpreadsheetStore["locale"];
  selection: SpreadsheetStore["selection"];
  sheets: SpreadsheetStore["sheets"];
  showClipboardOverlay: SpreadsheetStore["showClipboardOverlay"];
  spillAnchor: SelectionSpillAnchor | null;
  spreadsheetTables: SpreadsheetStore["tables"];
  thousandsSeparator: SpreadsheetStore["thousandsSeparator"];
}

export interface SelectGridRendererBaseInputDeps {
  reader: GridRendererCellReader;
}

export function createGridRendererRenderKey({
  activeSheet,
  activeSheetId,
  editingCell,
  editingSheetId,
  selection,
  spreadsheetTables,
}: Pick<
  SelectGridRendererBaseInput,
  | "activeSheet"
  | "activeSheetId"
  | "editingCell"
  | "editingSheetId"
  | "selection"
  | "spreadsheetTables"
>): string {
  return JSON.stringify({
    activeSheetId,
    cells: activeSheet?.cells ?? {},
    conditionalFormats: activeSheet?.conditionalFormats ?? [],
    editingCell,
    editingSheetId,
    merges: activeSheet?.merges ?? {},
    selection,
    tables: Object.values(spreadsheetTables)
      .filter((table) => table.sheetId === activeSheetId)
      .map((table) => ({
        id: table.id,
        name: table.name,
        range: table.range,
        hasHeaders: table.hasHeaders,
      })),
  });
}

export function selectGridRendererBaseInput(
  {
    activeSheet,
    activeSheetId,
    cellFormulaRefs,
    clipboard,
    clipboardMode,
    conditionalFormatInputRefs,
    dateOrderPreference,
    decimalSeparator,
    editingCell,
    editingSheetId,
    functionLanguage,
    locale,
    selection,
    sheets,
    showClipboardOverlay,
    spillAnchor,
    spreadsheetTables,
    thousandsSeparator,
  }: SelectGridRendererBaseInput,
  {
    reader,
  }: SelectGridRendererBaseInputDeps,
): GridRendererBaseInput {
  const displaySettings: GridRendererDisplaySettings = {
    dateOrderPreference,
    decimalSeparator,
    functionLanguage,
    locale,
    thousandsSeparator,
  };
  const activeSheetTables = Object.values(spreadsheetTables)
    .filter((table) => table.sheetId === activeSheetId);
  const activeSheetName = sheets[activeSheetId]?.name;
  const editingSheetName = editingSheetId
    ? sheets[editingSheetId]?.name
    : activeSheetName;
  const formulaRefs = cellFormulaRefs.length > 0
    ? cellFormulaRefs
    : conditionalFormatInputRefs;

  return {
    borderOverlayKeys: {
      borderEdgesKey: JSON.stringify(activeSheet?.borderEdges ?? {}),
      filteredRowsKey: JSON.stringify(activeSheet?.filteredRows ?? {}),
      hiddenColumnsKey: JSON.stringify(activeSheet?.hiddenColumns ?? {}),
      hiddenRowsKey: JSON.stringify(activeSheet?.hiddenRows ?? {}),
      mergesKey: JSON.stringify(activeSheet?.merges ?? {}),
    },
    cells: {
      displaySettings,
      reader,
      renderKey: createGridRendererRenderKey({
        activeSheet,
        activeSheetId,
        editingCell,
        editingSheetId,
        selection,
        spreadsheetTables,
      }),
    },
    clipboard: {
      activeSheetId,
      clipboard,
      clipboardMode,
      showClipboardOverlay,
    },
    fill: {
      editingCell,
      selection,
      spillAnchor,
    },
    headers: selection,
    referenceHighlights: {
      activeSheetName,
      editingSheetName,
      formulaRefs,
    },
    tables: {
      activeCell: selection.activeCell,
      activeSheetId,
      editingCell,
      tables: activeSheetTables,
    },
  };
}
