import { useCallback } from "react";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import type {
  FilterCellDisplayResolver,
  FilterColumnValueType,
  FilterHeaderColorOption,
  FilterHeaderOption,
  FilterMenuConditionDraft,
  FilterMenuConditionOperatorKey,
  FilterMenuDraftInput,
  WorksheetColorTarget,
  WorksheetFilterCriterion,
} from "./spreadsheet-ui-session";

export function useFilterHeaderStoreBridge() {
  const filterHeaderRenderKey = useSpreadsheetStore((state) => {
    const sheet = state.sheets[state.activeSheetId];
    return JSON.stringify({
      activeSheetId: state.activeSheetId,
      cells: sheet?.cells ?? {},
      filters: sheet?.filters ?? null,
    });
  });
  const filterMenuDataKey = useSpreadsheetStore((state) => {
    const sheet = state.sheets[state.activeSheetId];
    return JSON.stringify({
      activeSheetId: state.activeSheetId,
      cells: sheet?.cells ?? {},
      filterRange: sheet?.filters?.range ?? null,
      filterSort: sheet?.filters?.sort ?? null,
    });
  });
  const filterMenuSettingsKey = useSpreadsheetStore((s) => [
    s.locale,
    s.dateOrderPreference,
    s.decimalSeparator,
    s.thousandsSeparator,
  ].join("|"));

  const getFilterHeaderModel = useCallback((
    visibleColStart: number,
    visibleColEnd: number,
    resolveDisplayText: FilterCellDisplayResolver,
  ) => (
    useSpreadsheetStore.getState().getFilterHeaderModel(
      visibleColStart,
      visibleColEnd,
      resolveDisplayText,
    )
  ), []);

  const getFilterHeaderMenuModel = useCallback((
    col: number,
    resolveDisplayText: FilterCellDisplayResolver,
    blanksLabel: string,
  ) => (
    useSpreadsheetStore.getState().getFilterHeaderMenuModel(
      col,
      resolveDisplayText,
      blanksLabel,
    )
  ), []);

  const sortFilterRangeByColumn = useCallback((col: number, order: "asc" | "desc") => (
    useSpreadsheetStore.getState().sortFilterRangeByColumn(col, order)
  ), []);

  const sortFilterRangeByColor = useCallback((
    col: number,
    target: WorksheetColorTarget,
    color?: string,
  ) => (
    useSpreadsheetStore.getState().sortFilterRangeByColor(col, target, color)
  ), []);

  const setFilterColumnCriterion = useCallback((
    col: number,
    criterion: WorksheetFilterCriterion,
  ) => (
    useSpreadsheetStore.getState().setFilterColumnCriterion(col, criterion)
  ), []);

  const clearFilterColumn = useCallback((col: number) => (
    useSpreadsheetStore.getState().clearFilterColumn(col)
  ), []);

  const getInitialFilterMenuDraftState = useCallback((
    options: FilterHeaderOption[],
    filterColorOptions: FilterHeaderColorOption[],
    columnValueType: FilterColumnValueType,
    activeCriterion?: WorksheetFilterCriterion,
  ) => (
    useSpreadsheetStore.getState().getInitialFilterMenuDraftState(
      options,
      filterColorOptions,
      columnValueType,
      activeCriterion,
    )
  ), []);

  const getFilterConditionOperators = useCallback((columnValueType: FilterColumnValueType) => (
    useSpreadsheetStore.getState().getFilterConditionOperators(columnValueType)
  ), []);

  const isFilterConditionReady = useCallback((condition: FilterMenuConditionDraft) => (
    useSpreadsheetStore.getState().isFilterConditionReady(condition)
  ), []);

  const filterConditionOperatorNeedsValue = useCallback((
    operator: FilterMenuConditionOperatorKey,
  ) => (
    useSpreadsheetStore.getState().filterConditionOperatorNeedsValue(operator)
  ), []);

  const getDefaultFilterConditionValueOperator = useCallback((
    columnValueType: FilterColumnValueType,
  ) => (
    useSpreadsheetStore.getState().getDefaultFilterConditionValueOperator(columnValueType)
  ), []);

  const getDefaultFilterMenuSelectedKeys = useCallback((options: FilterHeaderOption[]) => (
    useSpreadsheetStore.getState().getDefaultFilterMenuSelectedKeys(options)
  ), []);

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

  return {
    areFilterCriteriaEqual,
    buildFilterMenuCriterion,
    clearFilterColumn,
    filterConditionOperatorNeedsValue,
    filterMenuDataKey,
    filterMenuSettingsKey,
    getDefaultFilterConditionValueOperator,
    getDefaultFilterMenuSelectedKeys,
    getFilterConditionOperators,
    getFilterHeaderMenuModel,
    getFilterHeaderModel,
    filterHeaderRenderKey,
    getInitialFilterMenuDraftState,
    isFilterConditionReady,
    setFilterColumnCriterion,
    sortFilterRangeByColor,
    sortFilterRangeByColumn,
  };
}
