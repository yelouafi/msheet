import { useEffect, useMemo, useRef, useState } from "react";
import type { ConditionalFormatRule, SelectionRange } from "./spreadsheet-ui-session";
import {
  conditionalFormatRulesIntersectRanges,
} from "../store/conditional-format-helpers";
import type { ConditionalFormatRuleScope } from "./conditional-format-rules-list";
import type { useConditionalFormatPanelStoreBridge } from "./use-conditional-format-panel-store-bridge";
import { useUiStrings } from "./ui-i18n";

interface UseConditionalFormatRulesPanelArgs {
  allRules: ConditionalFormatRule[];
  clearAllConditionalFormatRules: () => boolean;
  clearSelectedConditionalFormatRules: () => void;
  conditionalFormatStore: ReturnType<typeof useConditionalFormatPanelStoreBridge>;
  getCurrentSelectionRanges: () => SelectionRange[];
  onClearAllRulesCleared: () => void;
}

export function useConditionalFormatRulesPanel({
  allRules,
  clearAllConditionalFormatRules,
  clearSelectedConditionalFormatRules,
  conditionalFormatStore,
  getCurrentSelectionRanges,
  onClearAllRulesCleared,
}: UseConditionalFormatRulesPanelArgs) {
  const { t } = useUiStrings();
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
      : allRules.filter((rule) => conditionalFormatRulesIntersectRanges([rule], ruleScopeSelectionRanges))),
    [allRules, ruleScope, ruleScopeSelectionRanges],
  );

  useEffect(() => {
    if (ruleScope !== "selection") return undefined;

    setRuleScopeSelectionRanges(getCurrentSelectionRanges());
    return conditionalFormatStore.subscribeSelectionRanges((nextRanges) => {
      setRuleScopeSelectionRanges(nextRanges);
    });
  }, [conditionalFormatStore, getCurrentSelectionRanges, ruleScope]);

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
    const { currentRules, selectionRanges } = conditionalFormatStore.getRulesMenuSnapshot();
    setRulesMenuAvailability({
      clearSelected: conditionalFormatRulesIntersectRanges(currentRules, selectionRanges),
      clearAll: currentRules.length > 0,
    });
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
    if (cleared) onClearAllRulesCleared();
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
