import type {
  FilterColumnValueType,
  FilterHeaderColorOption,
  FilterHeaderOption,
  FilterMenuConditionDraft,
  FilterMenuConditionOperator,
  FilterMenuConditionOperatorKey,
  FilterMenuDraftInput,
  WorksheetFilterCriterion,
} from "./spreadsheet-ui-session";
import type { FilterHeaderMenuDraftState } from "./filter-header-menu-draft-derived";

export interface FilterHeaderMenuModelServices {
  areFilterCriteriaEqual: (
    left: WorksheetFilterCriterion | null | undefined,
    right: WorksheetFilterCriterion | null | undefined,
  ) => boolean;
  buildFilterMenuCriterion: (
    draftInput: FilterMenuDraftInput,
    options: FilterHeaderOption[],
    filterColorOptions: FilterHeaderColorOption[],
    columnValueType: FilterColumnValueType,
  ) => WorksheetFilterCriterion | null | undefined;
  filterConditionOperatorNeedsValue: (operator: FilterMenuConditionOperatorKey) => boolean;
  getDefaultFilterConditionValueOperator: (
    columnValueType: FilterColumnValueType,
  ) => FilterMenuConditionOperator;
  getDefaultFilterMenuSelectedKeys: (options: FilterHeaderOption[]) => Set<string>;
  getFilterConditionOperators: (
    columnValueType: FilterColumnValueType,
  ) => FilterMenuConditionOperator[];
  getInitialFilterMenuDraftState: (
    options: FilterHeaderOption[],
    filterColorOptions: FilterHeaderColorOption[],
    columnValueType: FilterColumnValueType,
    activeCriterion?: WorksheetFilterCriterion,
  ) => FilterHeaderMenuDraftState;
  isFilterConditionReady: (condition: FilterMenuConditionDraft) => boolean;
}

export interface FilterHeaderMenuModelInput {
  activeCriterion?: WorksheetFilterCriterion;
  columnValueType: FilterColumnValueType;
  filterColorOptions: FilterHeaderColorOption[];
  options: FilterHeaderOption[];
}

interface FilterHeaderMenuModelContext extends FilterHeaderMenuModelInput {
  services: FilterHeaderMenuModelServices;
}

export interface FilterHeaderMenuModelCallbacks {
  areCriteriaEqual: (
    left: WorksheetFilterCriterion | null | undefined,
    right: WorksheetFilterCriterion | null | undefined,
  ) => boolean;
  buildCriterion: (
    draftInput: FilterMenuDraftInput,
  ) => WorksheetFilterCriterion | null | undefined;
  conditionOperatorNeedsValue: (operator: FilterMenuConditionOperatorKey) => boolean;
  getDefaultConditionValueOperator: () => FilterMenuConditionOperator;
  getDefaultSelectedKeys: () => Set<string>;
  isConditionReady: (condition: FilterMenuConditionDraft) => boolean;
}

export function getFilterHeaderMenuInitialDraftState({
  activeCriterion,
  columnValueType,
  filterColorOptions,
  options,
  services,
}: FilterHeaderMenuModelContext): FilterHeaderMenuDraftState {
  return services.getInitialFilterMenuDraftState(
    options,
    filterColorOptions,
    columnValueType,
    activeCriterion,
  );
}

export function getFilterHeaderMenuConditionOperators({
  columnValueType,
  services,
}: Pick<FilterHeaderMenuModelContext, "columnValueType" | "services">): FilterMenuConditionOperator[] {
  return services.getFilterConditionOperators(columnValueType);
}

export function createFilterHeaderMenuModelCallbacks({
  columnValueType,
  filterColorOptions,
  options,
  services,
}: FilterHeaderMenuModelContext): FilterHeaderMenuModelCallbacks {
  return {
    areCriteriaEqual: (left, right) => services.areFilterCriteriaEqual(left, right),
    buildCriterion: (draftInput) => services.buildFilterMenuCriterion(
      draftInput,
      options,
      filterColorOptions,
      columnValueType,
    ),
    conditionOperatorNeedsValue: (operator) => services.filterConditionOperatorNeedsValue(operator),
    getDefaultConditionValueOperator: () => (
      services.getDefaultFilterConditionValueOperator(columnValueType)
    ),
    getDefaultSelectedKeys: () => services.getDefaultFilterMenuSelectedKeys(options),
    isConditionReady: (condition) => services.isFilterConditionReady(condition),
  };
}
