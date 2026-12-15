import type { RefObject } from "react";
import {
  AddIcon,
  ChevronDownIcon,
} from "./icons";
import {IconButton} from "./kit/Button";
import {MenuItem} from "./kit/Menu";
import {PopoverMenu} from "./kit/PopoverMenu";
import {useUiStrings} from "./kit/ui-language";

interface ConditionalFormatRulesActionsMenuProps {
  rulesCount: number;
  rulesMenuAvailability: {
    clearSelected: boolean;
    clearAll: boolean;
  };
  rulesMenuOpen: boolean;
  rulesMenuAnchorRef: RefObject<HTMLButtonElement | null>;
  onClearAllRules: () => void;
  onClearSelectedRules: () => void;
  onCloseRulesMenu: () => void;
  onNewRule: () => void;
  onToggleRulesMenu: () => void;
}

export function ConditionalFormatRulesActionsMenu({
  rulesCount,
  rulesMenuAvailability,
  rulesMenuOpen,
  rulesMenuAnchorRef,
  onClearAllRules,
  onClearSelectedRules,
  onCloseRulesMenu,
  onNewRule,
  onToggleRulesMenu,
}: ConditionalFormatRulesActionsMenuProps) {
  const { t } = useUiStrings();

  return (
    <div className="flex items-center gap-1">
      <IconButton size="sm" label={t("conditionalFormat.newRule")} onClick={onNewRule}><AddIcon /></IconButton>
      <IconButton ref={rulesMenuAnchorRef} size="sm" label={t("conditionalFormat.ruleActions")} disabled={rulesCount === 0}
        aria-haspopup="menu" aria-expanded={rulesMenuOpen} onClick={onToggleRulesMenu}>
        <ChevronDownIcon className={rulesMenuOpen ? "rotate-180" : ""} />
      </IconButton>
      <PopoverMenu open={rulesMenuOpen} anchorRef={rulesMenuAnchorRef} onClose={onCloseRulesMenu} align="end" initialFocus="first"
        label={t("conditionalFormat.ruleActions")} popoverClassName="w-56">
        <MenuItem disabled={!rulesMenuAvailability.clearSelected} onClick={onClearSelectedRules}>{t("conditionalFormat.clearSelectedRules")}</MenuItem>
        <MenuItem destructive disabled={!rulesMenuAvailability.clearAll} onClick={onClearAllRules}>{t("conditionalFormat.clearAllRules")}</MenuItem>
      </PopoverMenu>
    </div>
  );
}
