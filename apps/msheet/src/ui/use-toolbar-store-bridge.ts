import { useMemo } from "react";
import {
  useActiveCellFormat,
  useActiveCellInput,
  useActiveCellLabel,
  useActiveCellValue,
  useCanMergeSelection,
  useHasBorderInSelection,
  useHasMergeInSelection,
  useHasSingleSelectionRange,
} from "../store/toolbar-selectors";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import { CELL_TEXT_SIZE } from "./cell-text-layout";
import type {
  BorderLineStyle,
  BorderPreset,
  CellData,
  CellFormat,
  CellWrapStyle,
  SpreadsheetPasteSpecialMode,
  SpreadsheetSettings,
} from "./spreadsheet-ui-session";

type SpreadsheetStoreState = ReturnType<typeof useSpreadsheetStore.getState>;
type ActiveCellFormat = CellFormat | undefined;

export interface ToolbarEditingStoreBridge {
  isEditing: boolean;
}

export function useToolbarEditingStoreBridge(): ToolbarEditingStoreBridge {
  const editingCell = useSpreadsheetStore((state) => state.editingCell);

  return {
    isEditing: editingCell !== null,
  };
}

export interface ToolbarHistoryStoreBridge {
  redo: SpreadsheetStoreState["redo"];
  undo: SpreadsheetStoreState["undo"];
}

export function useToolbarHistoryStoreBridge(): ToolbarHistoryStoreBridge {
  const undo = useSpreadsheetStore((state) => state.undo);
  const redo = useSpreadsheetStore((state) => state.redo);

  return {
    redo,
    undo,
  };
}

export interface ToolbarClipboardStoreBridge {
  hasClipboard: boolean;
  pasteSpecial: (mode: SpreadsheetPasteSpecialMode) => void;
}

export function useToolbarClipboardStoreBridge(): ToolbarClipboardStoreBridge {
  const clipboard = useSpreadsheetStore((state) => state.clipboard);
  const clipboardMode = useSpreadsheetStore((state) => state.clipboardMode);
  const pasteSpecial = useSpreadsheetStore((state) => state.pasteSpecial);

  return {
    hasClipboard: clipboard !== null && clipboardMode !== null,
    pasteSpecial,
  };
}

export interface ToolbarFormattingStoreBridge {
  activeCellData: CellData | undefined;
  activeCellFormat: ActiveCellFormat;
  activeCellLabel: string;
  currencySymbol: SpreadsheetSettings["currencySymbol"];
  customColors: SpreadsheetStoreState["customColors"];
  currentDisplayFormat: string | undefined;
  currentFontFamily: string | undefined;
  currentFontSize: number;
  currentWrapStyle: CellWrapStyle;
  dateOrderPreference: SpreadsheetSettings["dateOrderPreference"];
  decimalSeparator: SpreadsheetSettings["decimalSeparator"];
  formatSelectedCells: SpreadsheetStoreState["formatSelectedCells"];
  functionLanguage: SpreadsheetSettings["functionLanguage"];
  locale: SpreadsheetSettings["locale"];
  rememberCustomColor: SpreadsheetStoreState["rememberCustomColor"];
  thousandsSeparator: SpreadsheetSettings["thousandsSeparator"];
}

export function useToolbarFormattingStoreBridge(): ToolbarFormattingStoreBridge {
  const dateOrderPreference = useSpreadsheetStore((state) => state.dateOrderPreference);
  const decimalSeparator = useSpreadsheetStore((state) => state.decimalSeparator);
  const thousandsSeparator = useSpreadsheetStore((state) => state.thousandsSeparator);
  const currencySymbol = useSpreadsheetStore((state) => state.currencySymbol);
  const locale = useSpreadsheetStore((state) => state.locale);
  const functionLanguage = useSpreadsheetStore((state) => state.functionLanguage);
  const formatSelectedCells = useSpreadsheetStore((state) => state.formatSelectedCells);
  const customColors = useSpreadsheetStore((state) => state.customColors);
  const rememberCustomColor = useSpreadsheetStore((state) => state.rememberCustomColor);
  const activeCellLabel = useActiveCellLabel();
  const activeCellInput = useActiveCellInput();
  const activeCellValue = useActiveCellValue();
  const activeCellFormat = useActiveCellFormat();
  const activeCellData = useMemo<CellData | undefined>(() => {
    if (activeCellInput === "" && activeCellValue === null && !activeCellFormat) {
      return undefined;
    }

    return {
      input: activeCellInput,
      value: activeCellValue,
      ...(activeCellFormat ? { format: activeCellFormat } : {}),
    };
  }, [activeCellInput, activeCellValue, activeCellFormat]);

  return {
    activeCellData,
    activeCellFormat,
    activeCellLabel,
    currencySymbol,
    customColors,
    currentDisplayFormat: activeCellFormat?.displayFormat,
    currentFontFamily: activeCellFormat?.fontFamily,
    currentFontSize: activeCellFormat?.fontSize ?? CELL_TEXT_SIZE,
    currentWrapStyle: activeCellFormat?.wrapStyle ?? "overflow",
    dateOrderPreference,
    decimalSeparator,
    formatSelectedCells,
    functionLanguage,
    locale,
    rememberCustomColor,
    thousandsSeparator,
  };
}

export interface ToolbarBorderStoreBridge {
  applyBorderPreset: (preset: BorderPreset) => void;
  hasSelectionBorders: boolean;
  nextBorderColor: string;
  nextBorderLineStyle: BorderLineStyle;
  nextBorderWidth: number;
  setNextBorderColor: (color: string) => void;
  setNextBorderLineStyle: (lineStyle: BorderLineStyle) => void;
  setNextBorderWidth: (width: number) => void;
}

export function useToolbarBorderStoreBridge(): ToolbarBorderStoreBridge {
  const nextBorderColor = useSpreadsheetStore((state) => state.nextBorderColor);
  const nextBorderWidth = useSpreadsheetStore((state) => state.nextBorderWidth);
  const nextBorderLineStyle = useSpreadsheetStore((state) => state.nextBorderLineStyle);
  const setNextBorderColor = useSpreadsheetStore((state) => state.setNextBorderColor);
  const setNextBorderWidth = useSpreadsheetStore((state) => state.setNextBorderWidth);
  const setNextBorderLineStyle = useSpreadsheetStore((state) => state.setNextBorderLineStyle);
  const applyBorderPreset = useSpreadsheetStore((state) => state.applyBorderPreset);
  const hasSelectionBorders = useHasBorderInSelection();

  return {
    applyBorderPreset,
    hasSelectionBorders,
    nextBorderColor,
    nextBorderLineStyle,
    nextBorderWidth,
    setNextBorderColor,
    setNextBorderLineStyle,
    setNextBorderWidth,
  };
}

export interface ToolbarMergeStoreBridge {
  canMergeAll: boolean;
  canMergeHorizontally: boolean;
  canMergeVertically: boolean;
  hasMerge: boolean;
  hasSingleSelectionRange: boolean;
  mergeSelectedCells: SpreadsheetStoreState["mergeSelectedCells"];
  mergeSelectedCellsHorizontally: SpreadsheetStoreState["mergeSelectedCellsHorizontally"];
  mergeSelectedCellsVertically: SpreadsheetStoreState["mergeSelectedCellsVertically"];
  splitSelectedCells: SpreadsheetStoreState["splitSelectedCells"];
}

export function useToolbarMergeStoreBridge(): ToolbarMergeStoreBridge {
  const mergeSelectedCells = useSpreadsheetStore((state) => state.mergeSelectedCells);
  const mergeSelectedCellsHorizontally = useSpreadsheetStore(
    (state) => state.mergeSelectedCellsHorizontally,
  );
  const mergeSelectedCellsVertically = useSpreadsheetStore(
    (state) => state.mergeSelectedCellsVertically,
  );
  const splitSelectedCells = useSpreadsheetStore((state) => state.splitSelectedCells);
  const hasSingleSelectionRange = useHasSingleSelectionRange();
  const canMergeAll = useCanMergeSelection("all");
  const canMergeHorizontally = useCanMergeSelection("horizontal");
  const canMergeVertically = useCanMergeSelection("vertical");
  const hasMerge = useHasMergeInSelection();

  return {
    canMergeAll,
    canMergeHorizontally,
    canMergeVertically,
    hasMerge,
    hasSingleSelectionRange,
    mergeSelectedCells,
    mergeSelectedCellsHorizontally,
    mergeSelectedCellsVertically,
    splitSelectedCells,
  };
}

export interface ToolbarFilterStoreBridge {
  canClearFilters: boolean;
  canCreateFilter: boolean;
  clearRangeFilters: SpreadsheetStoreState["clearRangeFilters"];
  createFilterFromSelection: SpreadsheetStoreState["createRangeFilterFromSelection"];
}

export function useToolbarFilterStoreBridge(): ToolbarFilterStoreBridge {
  const canCreateFilter = useSpreadsheetStore((state) => state.canCreateRangeFilter());
  const createFilterFromSelection = useSpreadsheetStore(
    (state) => state.createRangeFilterFromSelection,
  );
  const canClearFilters = useSpreadsheetStore((state) => state.canClearRangeFilters());
  const clearRangeFilters = useSpreadsheetStore((state) => state.clearRangeFilters);

  return {
    canClearFilters,
    canCreateFilter,
    clearRangeFilters,
    createFilterFromSelection,
  };
}

export interface ToolbarClearStoreBridge {
  clearSelectedAll: SpreadsheetStoreState["clearSelectedAll"];
  clearSelectedCells: SpreadsheetStoreState["clearSelectedCells"];
  clearSelectedFormatting: SpreadsheetStoreState["clearSelectedFormatting"];
}

export function useToolbarClearStoreBridge(): ToolbarClearStoreBridge {
  const clearSelectedCells = useSpreadsheetStore((state) => state.clearSelectedCells);
  const clearSelectedFormatting = useSpreadsheetStore((state) => state.clearSelectedFormatting);
  const clearSelectedAll = useSpreadsheetStore((state) => state.clearSelectedAll);

  return {
    clearSelectedAll,
    clearSelectedCells,
    clearSelectedFormatting,
  };
}

export interface ToolbarSettingsStoreBridge {
  displayLanguage: SpreadsheetStoreState["displayLanguage"];
  setDisplayLanguage: SpreadsheetStoreState["setDisplayLanguage"];
  setSettings: SpreadsheetStoreState["setSettings"];
  settings: SpreadsheetSettings;
}

export function useToolbarSettingsStoreBridge(): ToolbarSettingsStoreBridge {
  const dateOrderPreference = useSpreadsheetStore((state) => state.dateOrderPreference);
  const decimalSeparator = useSpreadsheetStore((state) => state.decimalSeparator);
  const thousandsSeparator = useSpreadsheetStore((state) => state.thousandsSeparator);
  const currencySymbol = useSpreadsheetStore((state) => state.currencySymbol);
  const locale = useSpreadsheetStore((state) => state.locale);
  const functionLanguage = useSpreadsheetStore((state) => state.functionLanguage);
  const displayLanguage = useSpreadsheetStore((state) => state.displayLanguage);
  const setSettings = useSpreadsheetStore((state) => state.setSettings);
  const setDisplayLanguage = useSpreadsheetStore((state) => state.setDisplayLanguage);

  return {
    displayLanguage,
    setDisplayLanguage,
    setSettings,
    settings: {
      currencySymbol,
      dateOrderPreference,
      decimalSeparator,
      functionLanguage,
      locale,
      thousandsSeparator,
    },
  };
}
