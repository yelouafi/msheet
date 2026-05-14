import { useCallback, useMemo } from "react";
import type {
  FilterColumnValueType,
  FilterHeaderColorOption,
  FilterHeaderMenuDraftModel,
  FilterHeaderOption,
  FilterMenuConditionDraft,
  FilterMenuConditionOperatorKey,
} from "./spreadsheet-ui-session";
import { useFilterHeaderConditionStoreBridge } from "./use-filter-header-condition-store-bridge";
import {
  createFilterHeaderMenuModelCallbacks,
} from "./filter-header-menu-model-derived";

interface UseFilterHeaderMenuModelOptions {
  draft: FilterHeaderMenuDraftModel;
  options: FilterHeaderOption[];
  filterColorOptions: FilterHeaderColorOption[];
  columnValueType: FilterColumnValueType;
}

export function useFilterHeaderMenuModel({
  draft,
  options,
  filterColorOptions,
  columnValueType,
}: UseFilterHeaderMenuModelOptions) {
  const services = useFilterHeaderConditionStoreBridge();

  const conditionOperators = useMemo(
    () => draft.conditionOperators.map(({ operator }) => operator),
    [draft.conditionOperators],
  );

  const conditionOperatorNeedsValue = useCallback((
    operator: FilterMenuConditionOperatorKey,
  ) => {
    if (operator === "chooseOne") return false;
    return draft.conditionOperators.find((item) => item.operator === operator)?.needsValue ?? true;
  }, [draft.conditionOperators]);

  const isConditionReady = useCallback((condition: FilterMenuConditionDraft) => (
    condition.operator !== "chooseOne"
    && (!conditionOperatorNeedsValue(condition.operator) || condition.value.trim() !== "")
  ), [conditionOperatorNeedsValue]);

  const getDefaultConditionValueOperator = useCallback(
    () => draft.defaultConditionValueOperator,
    [draft.defaultConditionValueOperator],
  );

  const getDefaultSelectedKeys = useCallback(
    () => new Set(draft.defaultSelectedKeys),
    [draft.defaultSelectedKeys],
  );

  const callbacks = useMemo(
    () => createFilterHeaderMenuModelCallbacks({
      services,
      options,
      filterColorOptions,
      columnValueType,
    }),
    [columnValueType, filterColorOptions, options, services],
  );

  return {
    initialDraftState: draft.initialDraftState,
    conditionOperators,
    conditionOperatorNeedsValue,
    getDefaultConditionValueOperator,
    getDefaultSelectedKeys,
    isConditionReady,
    ...callbacks,
  };
}
