import type {
  FilterColumnValueType,
  FilterHeaderColorOption,
  FilterHeaderOption,
  FilterMenuDraftInput,
  WorksheetFilterCriterion,
} from "./spreadsheet-ui-session";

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
}

export interface FilterHeaderMenuModelInput {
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
  };
}
