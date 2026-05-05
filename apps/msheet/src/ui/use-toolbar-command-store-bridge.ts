import {
  useCanMergeSelection,
  useHasMergeInSelection,
  useHasSingleSelectionRange,
} from "../store/toolbar-selectors";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import type { SpreadsheetPasteSpecialMode } from "./spreadsheet-ui-session";

type SpreadsheetStoreState = ReturnType<typeof useSpreadsheetStore.getState>;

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
