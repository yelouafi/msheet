import { useCallback, useMemo } from "react";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import type {
  FilterColumnValueType,
  FilterHeaderColorOption,
  FilterHeaderOption,
  FilterMenuConditionDraft,
  FilterMenuConditionOperatorKey,
  FilterMenuDraftInput,
  WorksheetFilterCriterion,
} from "./spreadsheet-ui-session";

export function useFilterHeaderConditionStoreBridge() {
  const filterMenuSettingsKey = useSpreadsheetStore((s) => [
    s.locale,
    s.dateOrderPreference,
    s.decimalSeparator,
    s.thousandsSeparator,
  ].join("|"));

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

  return useMemo(() => ({
    areFilterCriteriaEqual,
    buildFilterMenuCriterion,
    filterConditionOperatorNeedsValue,
    filterMenuSettingsKey,
    getDefaultFilterConditionValueOperator,
    getDefaultFilterMenuSelectedKeys,
    getFilterConditionOperators,
    getInitialFilterMenuDraftState,
    isFilterConditionReady,
  }), [
    areFilterCriteriaEqual,
    buildFilterMenuCriterion,
    filterConditionOperatorNeedsValue,
    filterMenuSettingsKey,
    getDefaultFilterConditionValueOperator,
    getDefaultFilterMenuSelectedKeys,
    getFilterConditionOperators,
    getInitialFilterMenuDraftState,
    isFilterConditionReady,
  ]);
}
