import { useCallback, useMemo } from "react";
import type {
  FilterHeaderMenuDraftModel,
  FilterMenuConditionDraft,
  FilterMenuConditionOperatorKey,
} from "./spreadsheet-ui-session";

interface UseFilterHeaderMenuModelOptions {
  draft: FilterHeaderMenuDraftModel;
}

export function useFilterHeaderMenuModel({
  draft,
}: UseFilterHeaderMenuModelOptions) {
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

  return {
    areCriteriaEqual: draft.areCriteriaEqual,
    buildCriterion: draft.buildCriterion,
    initialDraftState: draft.initialDraftState,
    conditionOperators,
    conditionOperatorNeedsValue,
    getDefaultConditionValueOperator,
    getDefaultSelectedKeys,
    isConditionReady,
  };
}
