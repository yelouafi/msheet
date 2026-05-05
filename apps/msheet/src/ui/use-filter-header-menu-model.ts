import { useCallback, useMemo } from "react";
import type {
  FilterColumnValueType,
  FilterHeaderColorOption,
  FilterHeaderOption,
  FilterMenuConditionDraft,
  FilterMenuConditionOperatorKey,
  FilterMenuDraftInput,
  WorksheetFilterCriterion,
} from "./spreadsheet-ui-session";
import { useFilterHeaderConditionStoreBridge } from "./use-filter-header-condition-store-bridge";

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
  const {
    areFilterCriteriaEqual,
    buildFilterMenuCriterion,
    filterConditionOperatorNeedsValue,
    filterMenuSettingsKey,
    getDefaultFilterConditionValueOperator,
    getDefaultFilterMenuSelectedKeys,
    getFilterConditionOperators,
    getInitialFilterMenuDraftState,
    isFilterConditionReady,
  } = useFilterHeaderConditionStoreBridge();

  const initialDraftState = useMemo(
    () => getInitialFilterMenuDraftState(
      options,
      filterColorOptions,
      columnValueType,
      activeCriterion,
    ),
    [
      activeCriterion,
      columnValueType,
      filterColorOptions,
      filterMenuSettingsKey,
      getInitialFilterMenuDraftState,
      options,
    ],
  );

  const conditionOperators = useMemo(
    () => getFilterConditionOperators(columnValueType),
    [columnValueType, getFilterConditionOperators],
  );

  const isConditionReady = useCallback((condition: FilterMenuConditionDraft) => (
    isFilterConditionReady(condition)
  ), [isFilterConditionReady]);

  const conditionOperatorNeedsValue = useCallback((operator: FilterMenuConditionOperatorKey) => (
    filterConditionOperatorNeedsValue(operator)
  ), [filterConditionOperatorNeedsValue]);

  const getDefaultConditionValueOperator = useCallback(() => (
    getDefaultFilterConditionValueOperator(columnValueType)
  ), [columnValueType, getDefaultFilterConditionValueOperator]);

  const getDefaultSelectedKeys = useCallback(() => (
    getDefaultFilterMenuSelectedKeys(options)
  ), [getDefaultFilterMenuSelectedKeys, options]);

  const buildCriterion = useCallback((draftInput: FilterMenuDraftInput) => (
    buildFilterMenuCriterion(
      draftInput,
      options,
      filterColorOptions,
      columnValueType,
    )
  ), [
    buildFilterMenuCriterion,
    columnValueType,
    filterColorOptions,
    filterMenuSettingsKey,
    options,
  ]);

  const areCriteriaEqual = useCallback((
    left: WorksheetFilterCriterion | null | undefined,
    right: WorksheetFilterCriterion | null | undefined,
  ) => (
    areFilterCriteriaEqual(left, right)
  ), [areFilterCriteriaEqual]);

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
