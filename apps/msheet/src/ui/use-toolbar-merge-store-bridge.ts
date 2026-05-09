import { useCallback } from "react";
import {
  useCanMergeSelection,
  useHasMergeInSelection,
  useHasSingleSelectionRange,
} from "../store/toolbar-selectors";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import { useGridFocusReturn } from "./use-grid-focus-return";

type SpreadsheetStoreState = ReturnType<typeof useSpreadsheetStore.getState>;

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
  const returnFocusToGrid = useGridFocusReturn();
  const mergeSelectedCellsAndFocus = useCallback(() => {
    mergeSelectedCells();
    returnFocusToGrid();
  }, [mergeSelectedCells, returnFocusToGrid]);
  const mergeSelectedCellsHorizontallyAndFocus = useCallback(() => {
    mergeSelectedCellsHorizontally();
    returnFocusToGrid();
  }, [mergeSelectedCellsHorizontally, returnFocusToGrid]);
  const mergeSelectedCellsVerticallyAndFocus = useCallback(() => {
    mergeSelectedCellsVertically();
    returnFocusToGrid();
  }, [mergeSelectedCellsVertically, returnFocusToGrid]);
  const splitSelectedCellsAndFocus = useCallback(() => {
    splitSelectedCells();
    returnFocusToGrid();
  }, [splitSelectedCells, returnFocusToGrid]);

  return {
    canMergeAll,
    canMergeHorizontally,
    canMergeVertically,
    hasMerge,
    hasSingleSelectionRange,
    mergeSelectedCells: mergeSelectedCellsAndFocus,
    mergeSelectedCellsHorizontally: mergeSelectedCellsHorizontallyAndFocus,
    mergeSelectedCellsVertically: mergeSelectedCellsVerticallyAndFocus,
    splitSelectedCells: splitSelectedCellsAndFocus,
  };
}
