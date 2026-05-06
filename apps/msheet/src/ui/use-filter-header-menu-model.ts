import { useMemo } from "react";
import type {
  FilterColumnValueType,
  FilterHeaderColorOption,
  FilterHeaderOption,
  WorksheetFilterCriterion,
} from "./spreadsheet-ui-session";
import { useFilterHeaderConditionStoreBridge } from "./use-filter-header-condition-store-bridge";
import {
  createFilterHeaderMenuModelCallbacks,
  getFilterHeaderMenuConditionOperators,
  getFilterHeaderMenuInitialDraftState,
} from "./filter-header-menu-model-derived";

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
  const services = useFilterHeaderConditionStoreBridge();

  const initialDraftState = useMemo(
    () => getFilterHeaderMenuInitialDraftState({
      services,
      options,
      filterColorOptions,
      columnValueType,
      activeCriterion,
    }),
    [
      activeCriterion,
      columnValueType,
      filterColorOptions,
      options,
      services,
    ],
  );

  const conditionOperators = useMemo(
    () => getFilterHeaderMenuConditionOperators({
      services,
      columnValueType,
    }),
    [columnValueType, services],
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
    initialDraftState,
    conditionOperators,
    ...callbacks,
  };
}
