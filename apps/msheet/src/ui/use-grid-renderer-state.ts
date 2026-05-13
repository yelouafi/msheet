import { useMemo } from "react";
import {
  createGridCellReadContext,
  getGridCellReadModel,
  getGridCellReadModels,
} from "../store/grid-read-model";
import { useSelectionSpillAnchor } from "../store/fill-handle-selectors";
import { useFormulaRefs } from "../store/formula-editor-selectors";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import type { CreateGridRendererSnapshotInput } from "./grid-renderer-snapshot-builder";
import type {
  GridRendererCellReader,
  GridRendererDisplaySettings,
} from "./grid-renderer-cell-source";

const GRID_RENDERER_CELL_READER: GridRendererCellReader = {
  createReadContext: createGridCellReadContext,
  getCellReadModel: getGridCellReadModel,
  getCellReadModels: getGridCellReadModels,
};

export type GridRendererState = Pick<
  CreateGridRendererSnapshotInput,
  | "borderOverlayKeys"
  | "cells"
  | "clipboard"
  | "fill"
  | "headers"
  | "referenceHighlights"
  | "tables"
>;

export function useGridRendererState(): GridRendererState {
  const dateOrderPreference = useSpreadsheetStore((state) => state.dateOrderPreference);
  const decimalSeparator = useSpreadsheetStore((state) => state.decimalSeparator);
  const functionLanguage = useSpreadsheetStore((state) => state.functionLanguage);
  const locale = useSpreadsheetStore((state) => state.locale);
  const thousandsSeparator = useSpreadsheetStore((state) => state.thousandsSeparator);
  const renderKey = useSpreadsheetStore((state) => {
    const sheet = state.sheets[state.activeSheetId];
    return JSON.stringify({
      activeSheetId: state.activeSheetId,
      cells: sheet?.cells ?? {},
      conditionalFormats: sheet?.conditionalFormats ?? [],
      editingCell: state.editingCell,
      editingSheetId: state.editingSheetId,
      merges: sheet?.merges ?? {},
      selection: state.selection,
      tables: Object.values(state.tables)
        .filter((table) => table.sheetId === state.activeSheetId)
        .map((table) => ({
          id: table.id,
          name: table.name,
          range: table.range,
          hasHeaders: table.hasHeaders,
        })),
    });
  });
  const displaySettings = useMemo<GridRendererDisplaySettings>(
    () => ({
      dateOrderPreference,
      decimalSeparator,
      functionLanguage,
      locale,
      thousandsSeparator,
    }),
    [
      dateOrderPreference,
      decimalSeparator,
      functionLanguage,
      locale,
      thousandsSeparator,
    ],
  );
  const cells = useMemo(
    () => ({
      displaySettings,
      reader: GRID_RENDERER_CELL_READER,
      renderKey,
    }),
    [
      displaySettings,
      renderKey,
    ],
  );
  const headers = useSpreadsheetStore((state) => state.selection);
  const activeSheetId = useSpreadsheetStore((state) => state.activeSheetId);
  const editingCell = useSpreadsheetStore((state) => state.editingCell);
  const clipboard = useSpreadsheetStore((state) => state.clipboard);
  const clipboardMode = useSpreadsheetStore((state) => state.clipboardMode);
  const showClipboardOverlay = useSpreadsheetStore((state) => state.showClipboardOverlay);
  const clipboardState = useMemo(
    () => ({
      activeSheetId,
      clipboard,
      clipboardMode,
      showClipboardOverlay,
    }),
    [
      activeSheetId,
      clipboard,
      clipboardMode,
      showClipboardOverlay,
    ],
  );
  const borderEdgesKey = useSpreadsheetStore((state) =>
    JSON.stringify(state.sheets[state.activeSheetId]?.borderEdges ?? {}),
  );
  const mergesKey = useSpreadsheetStore((state) =>
    JSON.stringify(state.sheets[state.activeSheetId]?.merges ?? {}),
  );
  const hiddenColumnsKey = useSpreadsheetStore((state) =>
    JSON.stringify(state.sheets[state.activeSheetId]?.hiddenColumns ?? {}),
  );
  const hiddenRowsKey = useSpreadsheetStore((state) =>
    JSON.stringify(state.sheets[state.activeSheetId]?.hiddenRows ?? {}),
  );
  const filteredRowsKey = useSpreadsheetStore((state) =>
    JSON.stringify(state.sheets[state.activeSheetId]?.filteredRows ?? {}),
  );
  const borderOverlayKeys = useMemo(
    () => ({
      borderEdgesKey,
      filteredRowsKey,
      hiddenColumnsKey,
      hiddenRowsKey,
      mergesKey,
    }),
    [
      borderEdgesKey,
      filteredRowsKey,
      hiddenColumnsKey,
      hiddenRowsKey,
      mergesKey,
    ],
  );
  const spillAnchor = useSelectionSpillAnchor();
  const fill = useMemo(
    () => ({
      editingCell,
      selection: headers,
      spillAnchor,
    }),
    [
      editingCell,
      headers,
      spillAnchor,
    ],
  );
  const cellFormulaRefs = useFormulaRefs();
  const conditionalFormatInputRefs = useSpreadsheetStore((state) => state.conditionalFormatInputRefs);
  const editingSheetId = useSpreadsheetStore((state) => state.editingSheetId);
  const sheets = useSpreadsheetStore((state) => state.sheets);
  const activeSheetName = sheets[activeSheetId]?.name;
  const editingSheetName = editingSheetId ? sheets[editingSheetId]?.name : activeSheetName;
  const formulaRefs = cellFormulaRefs.length > 0
    ? cellFormulaRefs
    : conditionalFormatInputRefs;
  const referenceHighlights = useMemo(
    () => ({
      activeSheetName,
      editingSheetName,
      formulaRefs,
    }),
    [
      activeSheetName,
      editingSheetName,
      formulaRefs,
    ],
  );
  const allTables = useSpreadsheetStore((state) => state.tables);
  const activeSheetTables = useMemo(
    () => Object.values(allTables).filter((table) => table.sheetId === activeSheetId),
    [
      activeSheetId,
      allTables,
    ],
  );
  const tables = useMemo(
    () => ({
      activeCell: headers.activeCell,
      activeSheetId,
      editingCell,
      tables: activeSheetTables,
    }),
    [
      activeSheetId,
      activeSheetTables,
      editingCell,
      headers.activeCell,
    ],
  );

  return useMemo(
    () => ({
      borderOverlayKeys,
      cells,
      clipboard: clipboardState,
      fill,
      headers,
      referenceHighlights,
      tables,
    }),
    [
      borderOverlayKeys,
      cells,
      clipboardState,
      fill,
      headers,
      referenceHighlights,
      tables,
    ],
  );
}
