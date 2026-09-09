import { useEffect, useMemo, useRef, useState } from "react";
import type {
  ConditionalFormatRuleReadView,
  SelectionRange,
} from "./spreadsheet-ui-session";
import type { ConditionalFormatRuleScope } from "./conditional-format-rules-list";
import type { ConditionalFormatSelectionModel } from "./use-conditional-format-selection-model";
import {getUiStrings} from "./ui-messages";
import type {DisplayLanguageSetting} from "./display-language";

interface UseConditionalFormatRulesPanelArgs {
  displayLanguage?: DisplayLanguageSetting;
  allRules: readonly ConditionalFormatRuleReadView[];
  clearAllConditionalFormatRules: () => boolean | Promise<boolean>;
  clearSelectedConditionalFormatRules: () => void;
  onClearAllRulesCleared: () => void;
  rulesIntersectRanges: (
    rules: readonly ConditionalFormatRuleReadView[],
    ranges: readonly SelectionRange[],
  ) => boolean;
  selectionStore: ConditionalFormatSelectionModel;
}

export function useConditionalFormatRulesPanel({
  displayLanguage,
  allRules,
  clearAllConditionalFormatRules,
  clearSelectedConditionalFormatRules,
  onClearAllRulesCleared,
  rulesIntersectRanges,
  selectionStore,
}: UseConditionalFormatRulesPanelArgs) {
  const { t } = getUiStrings(displayLanguage);
  const mounted = useRef(true);
  useEffect(() => {mounted.current = true; return () => {mounted.current = false;};}, []);
  const {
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
  const rulesMenuRef = useRef<HTMLDivElement | null>(null);
  const visibleRules = useMemo(
    () => (ruleScope === "worksheet"
      ? allRules
      : allRules.filter((rule) => rulesIntersectRanges([rule], ruleScopeSelectionRanges))),
    [allRules, ruleScope, ruleScopeSelectionRanges, rulesIntersectRanges],
  );

  useEffect(() => {
    if (ruleScope !== "selection") return undefined;

    setRuleScopeSelectionRanges(getCurrentSelectionRanges());
    return subscribeSelectionRanges((nextRanges) => {
      setRuleScopeSelectionRanges(nextRanges);
    });
  }, [getCurrentSelectionRanges, ruleScope, subscribeSelectionRanges]);

  useEffect(() => {
    if (!rulesMenuOpen) return undefined;

    const handlePointerDown = (event: MouseEvent) => {
      const target = event.target;
      if (target instanceof Node && rulesMenuRef.current?.contains(target)) return;
      setRulesMenuOpen(false);
    };
    const handleKeyDown = (event: KeyboardEvent) => {
      if (event.key === "Escape") setRulesMenuOpen(false);
    };

    document.addEventListener("mousedown", handlePointerDown);
    document.addEventListener("keydown", handleKeyDown);
    return () => {
      document.removeEventListener("mousedown", handlePointerDown);
      document.removeEventListener("keydown", handleKeyDown);
    };
  }, [rulesMenuOpen]);

  const closeRulesMenu = () => {
    setRulesMenuOpen(false);
  };

  const refreshRulesMenuAvailability = () => {
    setRulesMenuAvailability(getRulesMenuAvailability());
  };

  const toggleRulesMenu = () => {
    if (rulesMenuOpen) {
      setRulesMenuOpen(false);
      return;
    }

    refreshRulesMenuAvailability();
    setRulesMenuOpen(true);
  };

  const handleClearSelectedRules = () => {
    if (!rulesMenuAvailability.clearSelected) return;
    clearSelectedConditionalFormatRules();
    setRulesMenuOpen(false);
  };

  const handleClearAllRules = () => {
    if (!rulesMenuAvailability.clearAll) return;
    setRulesMenuOpen(false);
    if (!window.confirm(t("conditionalFormat.clearAllRulesConfirm"))) return;
    const cleared = clearAllConditionalFormatRules();
    if (typeof cleared === "boolean") {if (cleared) onClearAllRulesCleared();}
    else void cleared.then(accepted => {if (mounted.current && accepted) onClearAllRulesCleared();}, () => {});
  };

  const handleRuleScopeChange = (nextScope: ConditionalFormatRuleScope) => {
    if (nextScope === "selection") {
      setRuleScopeSelectionRanges(getCurrentSelectionRanges());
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
    rulesMenuAvailability,
    rulesMenuOpen,
    rulesMenuRef,
    toggleRulesMenu,
    visibleRules,
  };
}
