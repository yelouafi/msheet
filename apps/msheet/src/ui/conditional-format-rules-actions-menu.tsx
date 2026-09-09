import type { RefObject } from "react";
import {
  AddIcon,
  ChevronDownIcon,
} from "./icons";
import { useConditionalFormatUiStrings } from "./conditional-format-ui-language";

interface ConditionalFormatRulesActionsMenuProps {
  rulesCount: number;
  rulesMenuAvailability: {
    clearSelected: boolean;
    clearAll: boolean;
  };
  rulesMenuOpen: boolean;
  rulesMenuRef: RefObject<HTMLDivElement | null>;
  onClearAllRules: () => void;
  onClearSelectedRules: () => void;
  onNewRule: () => void;
  onToggleRulesMenu: () => void;
}

export function ConditionalFormatRulesActionsMenu({
  rulesCount,
  rulesMenuAvailability,
  rulesMenuOpen,
  rulesMenuRef,
  onClearAllRules,
  onClearSelectedRules,
  onNewRule,
  onToggleRulesMenu,
}: ConditionalFormatRulesActionsMenuProps) {
  const { t } = useConditionalFormatUiStrings();

  return (
    <div className="flex items-center gap-1">
      <button
        type="button"
        className="flex h-7 w-7 items-center justify-center rounded-md text-gray-600 hover:bg-gray-100"
        onClick={onNewRule}
        aria-label={t("conditionalFormat.newRule")}
        title={t("conditionalFormat.newRule")}
      >
        <AddIcon />
      </button>
      <div ref={rulesMenuRef} className="relative">
        <button
          type="button"
          className="flex h-7 w-7 items-center justify-center rounded-md text-gray-600 hover:bg-gray-100 disabled:cursor-not-allowed disabled:text-gray-300"
          onClick={onToggleRulesMenu}
          disabled={rulesCount === 0}
          aria-label={t("conditionalFormat.ruleActions")}
          title={t("conditionalFormat.ruleActions")}
          aria-haspopup="menu"
          aria-expanded={rulesMenuOpen}
        >
          <ChevronDownIcon className={rulesMenuOpen ? "rotate-180" : ""} />
        </button>
        {rulesMenuOpen ? (
          <div
            role="menu"
            aria-label={t("conditionalFormat.ruleActions")}
            className="absolute right-0 top-full z-40 mt-1 w-[220px] rounded-md border border-gray-200 bg-white p-1 shadow-lg"
          >
            <button
              type="button"
              role="menuitem"
              className="flex w-full items-center rounded px-2 py-1.5 text-left text-[12px] text-gray-700 hover:bg-gray-100 disabled:cursor-not-allowed disabled:text-gray-300 disabled:hover:bg-transparent"
              disabled={!rulesMenuAvailability.clearSelected}
              onClick={onClearSelectedRules}
            >
              {t("conditionalFormat.clearSelectedRules")}
            </button>
            <button
              type="button"
              role="menuitem"
              className="flex w-full items-center rounded px-2 py-1.5 text-left text-[12px] text-red-700 hover:bg-red-50 disabled:cursor-not-allowed disabled:text-gray-300 disabled:hover:bg-transparent"
              disabled={!rulesMenuAvailability.clearAll}
              onClick={onClearAllRules}
            >
              {t("conditionalFormat.clearAllRules")}
            </button>
          </div>
        ) : null}
      </div>
    </div>
  );
}
