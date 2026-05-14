import { useCallback, useMemo } from "react";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import type {
  FilterColumnValueType,
  FilterHeaderColorOption,
  FilterHeaderOption,
  FilterMenuDraftInput,
  WorksheetFilterCriterion,
} from "./spreadsheet-ui-session";

export function useFilterHeaderConditionStoreBridge() {
  const buildFilterMenuCriterion = useCallback((
    draftInput: FilterMenuDraftInput,
    options: FilterHeaderOption[],
    filterColorOptions: FilterHeaderColorOption[],
    columnValueType: FilterColumnValueType,
  ) => (
    useSpreadsheetStore.getState().buildFilterMenuCriterion(
      draftInput,
      options,
      filterColorOptions,
      columnValueType,
    )
  ), []);

  const areFilterCriteriaEqual = useCallback((
    left: WorksheetFilterCriterion | null | undefined,
    right: WorksheetFilterCriterion | null | undefined,
  ) => (
    useSpreadsheetStore.getState().areFilterCriteriaEqual(left, right)
  ), []);

  return useMemo(() => ({
    areFilterCriteriaEqual,
    buildFilterMenuCriterion,
  }), [
    areFilterCriteriaEqual,
    buildFilterMenuCriterion,
  ]);
}
