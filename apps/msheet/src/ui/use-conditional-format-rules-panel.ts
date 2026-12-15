import { useEffect, useMemo, useRef, useState } from "react";
import type {
  ConditionalFormatRuleReadView,
  SelectionRange,
} from "./spreadsheet-ui-session";
import type { ConditionalFormatRuleScope } from "./conditional-format-rules-list";
import type { ConditionalFormatSelectionModel } from "./conditional-format-panel-contract";

interface UseConditionalFormatRulesPanelArgs {
  allRules: readonly ConditionalFormatRuleReadView[];
  clearAllConditionalFormatRules: () => boolean | Promise<boolean>;
  clearSelectedConditionalFormatRules: () => void;
  onClearAllRulesCleared: () => void;
  rulesIntersectRanges: (
    rules: readonly ConditionalFormatRuleReadView[],
    ranges: readonly SelectionRange[],
  ) => boolean;
  selectionStore: ConditionalFormatSelectionModel;
  /** The worksheet whose rules the panel lists: selections on other sheets never re-scope the list. */
  ownerSheetId: string;
  /**
   * A rule form holds the panel (its range fields pick from the grid): the "current selection" scope keeps the
   * ranges it had, so the list does not jump while picking, and catches up with the selection once the form closes.
   */
  frozen: boolean;
}

export function useConditionalFormatRulesPanel({
  allRules,
  clearAllConditionalFormatRules,
  clearSelectedConditionalFormatRules,
  onClearAllRulesCleared,
  rulesIntersectRanges,
  selectionStore,
  ownerSheetId,
  frozen,
}: UseConditionalFormatRulesPanelArgs) {
  const mounted = useRef(true);
  useEffect(() => {mounted.current = true; return () => {mounted.current = false;};}, []);
  const {
    getActiveSheetId,
    getCurrentSelectionRanges,
    getRulesMenuAvailability,
    subscribeSelectionRanges,
  } = selectionStore;
  const [ruleScope, setRuleScope] = useState<ConditionalFormatRuleScope>("worksheet");
  const [ruleScopeSelectionRanges, setRuleScopeSelectionRanges] = useState<SelectionRange[]>(getCurrentSelectionRanges);
  const [rulesMenuOpen, setRulesMenuOpen] = useState(false);
  const [rulesMenuAvailability, setRulesMenuAvailability] = useState({
    clearSelected: false,
    clearAll: false,
  });
  const rulesMenuAnchorRef = useRef<HTMLButtonElement | null>(null);
  const visibleRules = useMemo(
    () => (ruleScope === "worksheet"
      ? allRules
      : allRules.filter((rule) => rulesIntersectRanges([rule], ruleScopeSelectionRanges))),
    [allRules, ruleScope, ruleScopeSelectionRanges, rulesIntersectRanges],
  );

  // The owner sheet's selection, tracked in either scope until a form opens (then frozen), so switching to the selection
  // scope while a form is open shows the selection the form opened on. Only the selection scope re-renders on a change.
  const liveRanges = useRef<SelectionRange[]>(ruleScopeSelectionRanges), scopeRef = useRef(ruleScope);
  scopeRef.current = ruleScope;
  useEffect(() => {
    if (frozen) return undefined;
    const track = (ranges: SelectionRange[]) => {liveRanges.current = ranges; if (scopeRef.current === "selection") setRuleScopeSelectionRanges(ranges);};
    if (getActiveSheetId() === ownerSheetId) track(getCurrentSelectionRanges());
    return subscribeSelectionRanges((nextRanges, activeSheetId) => {
      if (activeSheetId === ownerSheetId) track(nextRanges);
    });
  }, [frozen, getActiveSheetId, getCurrentSelectionRanges, ownerSheetId, subscribeSelectionRanges]);

  const closeRulesMenu = () => {
    setRulesMenuOpen(false);
  };

  const toggleRulesMenu = () => {
    if (rulesMenuOpen) {
      setRulesMenuOpen(false);
      return;
    }
    setRulesMenuAvailability(getRulesMenuAvailability());
    setRulesMenuOpen(true);
  };

  const handleClearSelectedRules = () => {
    if (!rulesMenuAvailability.clearSelected) return;
    clearSelectedConditionalFormatRules();
    setRulesMenuOpen(false);
  };

  // Clearing every rule asks inline, inside the panel (destructive confirmations in panels are inline, never modals).
  const [confirmingClearAll, setConfirmingClearAll] = useState(false);
  const handleClearAllRules = () => {
    if (!rulesMenuAvailability.clearAll) return;
    setRulesMenuOpen(false);
    setConfirmingClearAll(true);
  };
  const cancelClearAll = () => setConfirmingClearAll(false);
  const confirmClearAll = () => {
    setConfirmingClearAll(false);
    const cleared = clearAllConditionalFormatRules();
    if (typeof cleared === "boolean") {if (cleared) onClearAllRulesCleared();}
    else void cleared.then(accepted => {if (mounted.current && accepted) onClearAllRulesCleared();}, () => {});
  };

  const handleRuleScopeChange = (nextScope: ConditionalFormatRuleScope) => {
    if (nextScope === "selection") {
      if (!frozen && getActiveSheetId() === ownerSheetId) liveRanges.current = getCurrentSelectionRanges();
      setRuleScopeSelectionRanges(liveRanges.current);
    }
    setRuleScope(nextScope);
    setRulesMenuOpen(false);
  };

  return {
    closeRulesMenu,
    handleClearAllRules,
    handleClearSelectedRules,
    handleRuleScopeChange,
    ruleScope,
    ruleScopeSelectionRanges,
    rulesMenuAvailability,
    rulesMenuOpen,
    rulesMenuAnchorRef,
    toggleRulesMenu,
    confirmingClearAll,
    cancelClearAll,
    confirmClearAll,
    visibleRules,
  };
}
