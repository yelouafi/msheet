import { useCallback } from "react";
import {
  useCanMergeSelection,
  useHasMergeInSelection,
  useHasSingleSelectionRange,
} from "../store/toolbar-selectors";
import {
  mergeSelectedCells,
  mergeSelectedCellsHorizontally,
  mergeSelectedCellsVertically,
  splitSelectedCells,
} from "../store/toolbar-merge-model";
import { useGridFocusReturn } from "./use-grid-focus-return";

export interface ToolbarMergeStoreBridge {
  canMergeAll: boolean;
  canMergeHorizontally: boolean;
  canMergeVertically: boolean;
  hasMerge: boolean;
  hasSingleSelectionRange: boolean;
  mergeSelectedCells: () => void;
  mergeSelectedCellsHorizontally: () => void;
  mergeSelectedCellsVertically: () => void;
  splitSelectedCells: () => void;
}

export function useToolbarMergeStoreBridge(): ToolbarMergeStoreBridge {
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
