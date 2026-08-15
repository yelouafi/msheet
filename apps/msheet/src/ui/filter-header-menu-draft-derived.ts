import type {
  FilterHeaderOption,
  FilterMenuConditionDraft,
  FilterMenuConditionRelation,
  FilterMenuDraftInput,
  FilterMenuMode,
  WorksheetFilterCriterion,
} from "./spreadsheet-ui-session";
import { filterValueChecklistOptions } from "./filter-value-checklist";
import { setsEqual } from "./filter-header-menu-utils";

export interface FilterHeaderMenuDraftState extends Omit<FilterMenuDraftInput, "selectedKeys"> {
  selectedKeys: Set<string>;
}

interface FilterHeaderMenuDraftValues {
  firstCondition: FilterMenuConditionDraft;
  mode: FilterMenuMode;
  relation: FilterMenuConditionRelation;
  secondCondition: FilterMenuConditionDraft;
  selectedFilterColorKey: string;
  selectedKeys: ReadonlySet<string>;
}

interface FilterHeaderMenuDraftAvailabilityArgs {
  activeCriterion: WorksheetFilterCriterion | undefined;
  autoApply: boolean;
  draftCriterion: WorksheetFilterCriterion | null | undefined;
  isUiDirty: boolean;
  areCriteriaEqual: (
    left: WorksheetFilterCriterion | null | undefined,
    right: WorksheetFilterCriterion | null | undefined,
  ) => boolean;
}

export function getFilteredHeaderOptions(
  options: FilterHeaderOption[],
  deferredSearch: string,
): FilterHeaderOption[] {
  return filterValueChecklistOptions(options, deferredSearch);
}

export function buildFilterHeaderMenuDraftInput({
  firstCondition,
  mode,
  relation,
  secondCondition,
  selectedFilterColorKey,
  selectedKeys,
}: FilterHeaderMenuDraftValues): FilterMenuDraftInput {
  return {
    mode,
    relation,
    firstCondition,
    secondCondition,
    selectedKeys,
    selectedFilterColorKey,
  };
}

export function getFilterHeaderMenuSuggestionLabels(
  options: FilterHeaderOption[],
): string[] {
  return [...new Set(options.map((option) => option.label).filter((label) => label.trim() !== ""))];
}

export function isFilterHeaderMenuDraftDirty(
  values: FilterHeaderMenuDraftValues,
  initialDraftState: FilterHeaderMenuDraftState,
): boolean {
  return (
    values.mode !== initialDraftState.mode
    || values.relation !== initialDraftState.relation
    || !setsEqual(values.selectedKeys, initialDraftState.selectedKeys)
    || values.firstCondition.operator !== initialDraftState.firstCondition.operator
    || values.firstCondition.value !== initialDraftState.firstCondition.value
    || values.secondCondition.operator !== initialDraftState.secondCondition.operator
    || values.secondCondition.value !== initialDraftState.secondCondition.value
    || values.selectedFilterColorKey !== initialDraftState.selectedFilterColorKey
  );
}

export function getFilterHeaderMenuDraftAvailability({
  activeCriterion,
  autoApply,
  draftCriterion,
  isUiDirty,
  areCriteriaEqual,
}: FilterHeaderMenuDraftAvailabilityArgs): {
  canApply: boolean;
  canClear: boolean;
} {
  return {
    canApply: (
      !autoApply
      && draftCriterion !== undefined
      && !areCriteriaEqual(draftCriterion, activeCriterion)
    ),
    canClear: Boolean(activeCriterion) || isUiDirty,
  };
}
