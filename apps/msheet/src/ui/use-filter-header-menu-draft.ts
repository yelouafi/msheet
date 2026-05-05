import {
  useCallback,
  useDeferredValue,
  useEffect,
  useMemo,
  useState,
} from "react";
import type {
  FilterHeaderOption,
  FilterMenuConditionDraft,
  FilterMenuConditionRelation,
  FilterMenuDraftInput,
  FilterMenuMode,
  WorksheetFilterCriterion,
} from "./spreadsheet-ui-session";
import { EMPTY_CONDITION, setsEqual } from "./filter-header-menu-utils";

interface FilterHeaderMenuDraftState extends Omit<FilterMenuDraftInput, "selectedKeys"> {
  selectedKeys: Set<string>;
}

interface UseFilterHeaderMenuDraftOptions {
  activeCriterion?: WorksheetFilterCriterion;
  initialDraftState: FilterHeaderMenuDraftState;
  options: FilterHeaderOption[];
  areCriteriaEqual: (
    left: WorksheetFilterCriterion | null | undefined,
    right: WorksheetFilterCriterion | null | undefined,
  ) => boolean;
  buildCriterion: (draftInput: FilterMenuDraftInput) => WorksheetFilterCriterion | null | undefined;
  getDefaultSelectedKeys: () => Set<string>;
  isConditionReady: (condition: FilterMenuConditionDraft) => boolean;
  onApplyCriterion: (criterion: WorksheetFilterCriterion | null) => void;
  onClearFilter: () => void;
}

export function useFilterHeaderMenuDraft({
  activeCriterion,
  initialDraftState,
  options,
  areCriteriaEqual,
  buildCriterion,
  getDefaultSelectedKeys,
  isConditionReady,
  onApplyCriterion,
  onClearFilter,
}: UseFilterHeaderMenuDraftOptions) {
  const [search, setSearch] = useState("");
  const [autoApply, setAutoApply] = useState(true);
  const [mode, setMode] = useState<FilterMenuMode>(initialDraftState.mode);
  const [relation, setRelation] = useState<FilterMenuConditionRelation>(initialDraftState.relation);
  const [selectedKeys, setSelectedKeys] = useState<Set<string>>(new Set(initialDraftState.selectedKeys));
  const [firstCondition, setFirstCondition] = useState<FilterMenuConditionDraft>(initialDraftState.firstCondition);
  const [secondCondition, setSecondCondition] = useState<FilterMenuConditionDraft>(initialDraftState.secondCondition);
  const [selectedFilterColorKey, setSelectedFilterColorKey] = useState(initialDraftState.selectedFilterColorKey);
  const deferredSearch = useDeferredValue(search.trim().toLowerCase());
  const firstConditionReady = isConditionReady(firstCondition);

  useEffect(() => {
    setMode(initialDraftState.mode);
    setRelation(initialDraftState.relation);
    setSelectedKeys(new Set(initialDraftState.selectedKeys));
    setFirstCondition(initialDraftState.firstCondition);
    setSecondCondition(initialDraftState.secondCondition);
    setSelectedFilterColorKey(initialDraftState.selectedFilterColorKey);
    setAutoApply(true);
    setSearch("");
  }, [initialDraftState]);

  useEffect(() => {
    if (firstConditionReady) return;
    if (secondCondition.operator !== "chooseOne" || secondCondition.value !== "") {
      setSecondCondition({ ...EMPTY_CONDITION });
    }
    if (relation !== "and") {
      setRelation("and");
    }
  }, [firstConditionReady, relation, secondCondition.operator, secondCondition.value]);

  const filteredOptions = useMemo(() => {
    if (!deferredSearch) return options;
    return options.filter((option) => option.label.toLowerCase().includes(deferredSearch));
  }, [deferredSearch, options]);

  const draftInput = useMemo<FilterMenuDraftInput>(() => ({
    mode,
    relation,
    firstCondition,
    secondCondition,
    selectedKeys,
    selectedFilterColorKey,
  }), [firstCondition, mode, relation, secondCondition, selectedFilterColorKey, selectedKeys]);

  const draftCriterion = useMemo(
    () => buildCriterion(draftInput),
    [buildCriterion, draftInput],
  );

  useEffect(() => {
    if (
      !autoApply
      || draftCriterion === undefined
      || areCriteriaEqual(draftCriterion, activeCriterion)
    ) {
      return;
    }
    onApplyCriterion(draftCriterion ?? null);
  }, [activeCriterion, areCriteriaEqual, autoApply, draftCriterion, onApplyCriterion]);

  const suggestionLabels = useMemo(
    () => [...new Set(options.map((option) => option.label).filter((label) => label.trim() !== ""))],
    [options],
  );

  const isUiDirty = (
    mode !== initialDraftState.mode
    || relation !== initialDraftState.relation
    || !setsEqual(selectedKeys, initialDraftState.selectedKeys)
    || firstCondition.operator !== initialDraftState.firstCondition.operator
    || firstCondition.value !== initialDraftState.firstCondition.value
    || secondCondition.operator !== initialDraftState.secondCondition.operator
    || secondCondition.value !== initialDraftState.secondCondition.value
    || selectedFilterColorKey !== initialDraftState.selectedFilterColorKey
  );
  const canApply = (
    !autoApply
    && draftCriterion !== undefined
    && !areCriteriaEqual(draftCriterion, activeCriterion)
  );
  const canClear = Boolean(activeCriterion) || isUiDirty;

  const resetConditionDrafts = useCallback((nextRelation: FilterMenuConditionRelation = "and") => {
    setRelation(nextRelation);
    setFirstCondition({ ...EMPTY_CONDITION });
    setSecondCondition({ ...EMPTY_CONDITION });
  }, []);

  const switchToValuesMode = useCallback(() => {
    setMode("values");
    resetConditionDrafts();
    setSelectedFilterColorKey("");
  }, [resetConditionDrafts]);

  const switchToConditionsMode = useCallback(() => {
    setMode("conditions");
    setSelectedKeys(getDefaultSelectedKeys());
    setSelectedFilterColorKey("");
  }, [getDefaultSelectedKeys]);

  const switchToColorMode = useCallback((nextSelectedFilterColorKey: string) => {
    setMode("color");
    resetConditionDrafts();
    setSelectedKeys(getDefaultSelectedKeys());
    setSelectedFilterColorKey(nextSelectedFilterColorKey);
  }, [getDefaultSelectedKeys, resetConditionDrafts]);

  const updateCondition = useCallback((index: 0 | 1, nextDraft: FilterMenuConditionDraft) => {
    switchToConditionsMode();
    if (index === 0) {
      setFirstCondition(nextDraft);
      return;
    }
    setSecondCondition(nextDraft);
  }, [switchToConditionsMode]);

  const updateConditionRelation = useCallback((nextRelation: FilterMenuConditionRelation) => {
    switchToConditionsMode();
    setRelation(nextRelation);
  }, [switchToConditionsMode]);

  const toggleAllVisibleOptions = useCallback((checked: boolean) => {
    switchToValuesMode();
    setSelectedKeys((current) => {
      const next = new Set(current);
      for (const option of filteredOptions) {
        if (checked) {
          next.add(option.key);
        } else {
          next.delete(option.key);
        }
      }
      return next;
    });
  }, [filteredOptions, switchToValuesMode]);

  const toggleValueOption = useCallback((key: string, checked: boolean) => {
    switchToValuesMode();
    setSelectedKeys((current) => {
      const next = new Set(current);
      if (checked) {
        next.add(key);
      } else {
        next.delete(key);
      }
      return next;
    });
  }, [switchToValuesMode]);

  const applyDraftCriterion = useCallback(() => {
    if (!canApply || draftCriterion === undefined) return;
    onApplyCriterion(draftCriterion ?? null);
  }, [canApply, draftCriterion, onApplyCriterion]);

  const clearDraftCriterion = useCallback(() => {
    if (!canClear) return;
    setMode("values");
    setRelation("and");
    setSelectedKeys(getDefaultSelectedKeys());
    setFirstCondition({ ...EMPTY_CONDITION });
    setSecondCondition({ ...EMPTY_CONDITION });
    setSelectedFilterColorKey("");
    if (activeCriterion) {
      onClearFilter();
    }
  }, [activeCriterion, canClear, getDefaultSelectedKeys, onClearFilter]);

  return {
    autoApply,
    canApply,
    canClear,
    deferredSearch,
    filteredOptions,
    firstCondition,
    firstConditionReady,
    search,
    secondCondition,
    selectedFilterColorKey,
    selectedKeys,
    suggestionLabels,
    relation,
    applyDraftCriterion,
    clearDraftCriterion,
    setAutoApply,
    setSearch,
    switchToColorMode,
    toggleAllVisibleOptions,
    toggleValueOption,
    updateCondition,
    updateConditionRelation,
  };
}
