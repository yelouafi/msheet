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

interface UseFilterHeaderMenuModelOptions {
  options: FilterHeaderOption[];
  filterColorOptions: FilterHeaderColorOption[];
  columnValueType: FilterColumnValueType;
  activeCriterion?: WorksheetFilterCriterion;
}

export function useFilterHeaderMenuModel({
  options,
  filterColorOptions,
  columnValueType,
  activeCriterion,
}: UseFilterHeaderMenuModelOptions) {
  const filterMenuSettingsKey = useSpreadsheetStore((s) => [
    s.locale,
    s.dateOrderPreference,
    s.decimalSeparator,
    s.thousandsSeparator,
  ].join("|"));

  const initialDraftState = useMemo(
    () => useSpreadsheetStore.getState().getInitialFilterMenuDraftState(
      options,
      filterColorOptions,
      columnValueType,
      activeCriterion,
    ),
    [activeCriterion, columnValueType, filterColorOptions, filterMenuSettingsKey, options],
  );

  const conditionOperators = useMemo(
    () => useSpreadsheetStore.getState().getFilterConditionOperators(columnValueType),
    [columnValueType],
  );

  const isConditionReady = useCallback((condition: FilterMenuConditionDraft) => (
    useSpreadsheetStore.getState().isFilterConditionReady(condition)
  ), []);

  const conditionOperatorNeedsValue = useCallback((operator: FilterMenuConditionOperatorKey) => (
    useSpreadsheetStore.getState().filterConditionOperatorNeedsValue(operator)
  ), []);

  const getDefaultConditionValueOperator = useCallback(() => (
    useSpreadsheetStore.getState().getDefaultFilterConditionValueOperator(columnValueType)
  ), [columnValueType]);

  const getDefaultSelectedKeys = useCallback(() => (
    useSpreadsheetStore.getState().getDefaultFilterMenuSelectedKeys(options)
  ), [options]);

  const buildCriterion = useCallback((draftInput: FilterMenuDraftInput) => (
    useSpreadsheetStore.getState().buildFilterMenuCriterion(
      draftInput,
      options,
      filterColorOptions,
      columnValueType,
    )
  ), [columnValueType, filterColorOptions, filterMenuSettingsKey, options]);

  const areCriteriaEqual = useCallback((
    left: WorksheetFilterCriterion | null | undefined,
    right: WorksheetFilterCriterion | null | undefined,
  ) => (
    useSpreadsheetStore.getState().areFilterCriteriaEqual(left, right)
  ), []);

  return {
    initialDraftState,
    conditionOperators,
    isConditionReady,
    conditionOperatorNeedsValue,
    getDefaultConditionValueOperator,
    getDefaultSelectedKeys,
    buildCriterion,
    areCriteriaEqual,
  };
}
