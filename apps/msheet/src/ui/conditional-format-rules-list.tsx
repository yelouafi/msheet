import type { RefObject } from "react";
import type { ConditionalFormatRuleReadView } from "./spreadsheet-ui-session";
import { ConditionalFormatRuleListItem } from "./conditional-format-rule-list-item";
import { ConditionalFormatRulesActionsMenu } from "./conditional-format-rules-actions-menu";
import {Button} from "./kit/Button";
import {Select} from "./kit/inputs";
import {useUiStrings} from "./kit/ui-language";

export type ConditionalFormatRuleScope = "worksheet" | "selection";

interface ConditionalFormatRulesListProps {
  allRules: readonly ConditionalFormatRuleReadView[];
  visibleRules: readonly ConditionalFormatRuleReadView[];
  selectedRuleId: string | null;
  ruleScope: ConditionalFormatRuleScope;
  rulesMenuOpen: boolean;
  rulesMenuAvailability: {
    clearSelected: boolean;
    clearAll: boolean;
  };
  rulesMenuAnchorRef: RefObject<HTMLButtonElement | null>;
  formatRuleTarget: (rule: ConditionalFormatRuleReadView) => string;
  getRuleSummary: (rule: ConditionalFormatRuleReadView) => string;
  onNewRule: () => void;
  onToggleRulesMenu: () => void;
  onCloseRulesMenu: () => void;
  onClearSelectedRules: () => void;
  onClearAllRules: () => void;
  /** Clear all was chosen: the list shows an inline confirmation. */
  confirmingClearAll: boolean;
  onConfirmClearAll: () => void;
  onCancelClearAll: () => void;
  onRuleScopeChange: (scope: ConditionalFormatRuleScope) => void;
  onEditRule: (rule: ConditionalFormatRuleReadView) => void;
  onMoveRule: (ruleId: string, direction: "up" | "down") => void;
  onDuplicateRule: (ruleId: string) => void;
  onDeleteRule: (ruleId: string) => void;
}

/**
 * The rules of the panel's worksheet in priority order. Each row edits its rule and carries its own reorder, duplicate
 * and delete actions, so the rows are a list of actions rather than a single-select ListBox.
 */
export function ConditionalFormatRulesList({
  allRules,
  visibleRules,
  selectedRuleId,
  ruleScope,
  rulesMenuOpen,
  rulesMenuAvailability,
  rulesMenuAnchorRef,
  formatRuleTarget,
  getRuleSummary,
  onNewRule,
  onToggleRulesMenu,
  onCloseRulesMenu,
  onClearSelectedRules,
  onClearAllRules,
  confirmingClearAll,
  onConfirmClearAll,
  onCancelClearAll,
  onRuleScopeChange,
  onEditRule,
  onMoveRule,
  onDuplicateRule,
  onDeleteRule,
}: ConditionalFormatRulesListProps) {
  const { t } = useUiStrings();

  return (
    <section aria-label={t("conditionalFormat.rules")} className="flex flex-col gap-2">
      <div className="flex items-center justify-between">
        <h3 className="text-control font-medium text-fg-secondary">{t("conditionalFormat.rules")}</h3>
        <ConditionalFormatRulesActionsMenu
          rulesCount={allRules.length}
          rulesMenuAvailability={rulesMenuAvailability}
          rulesMenuOpen={rulesMenuOpen}
          rulesMenuAnchorRef={rulesMenuAnchorRef}
          onClearAllRules={onClearAllRules}
          onClearSelectedRules={onClearSelectedRules}
          onCloseRulesMenu={onCloseRulesMenu}
          onNewRule={onNewRule}
          onToggleRulesMenu={onToggleRulesMenu}
        />
      </div>
      {confirmingClearAll ? (
        <div role="group" aria-label={t("conditionalFormat.clearAllRules")} data-testid="conditional-format-clear-all-confirm"
          className="flex flex-col gap-2 rounded-control border border-danger bg-danger-subtle p-2">
          <p className="text-control text-fg">{t("conditionalFormat.clearAllRulesConfirm")}</p>
          <div className="flex justify-end gap-2">
            <Button size="sm" variant="ghost" onClick={onCancelClearAll}>{t("conditionalFormat.cancel")}</Button>
            <Button size="sm" variant="danger-subtle" onClick={onConfirmClearAll}>{t("conditionalFormat.clearAllConfirmAction")}</Button>
          </div>
        </div>
      ) : null}
      <Select
        className="w-full"
        value={ruleScope}
        onChange={(event) => onRuleScopeChange(event.target.value === "selection" ? "selection" : "worksheet")}
        aria-label={t("conditionalFormat.ruleScope")}
      >
        <option value="selection">{t("conditionalFormat.ruleScopeSelection")}</option>
        <option value="worksheet">{t("conditionalFormat.ruleScopeWorksheet")}</option>
      </Select>
      {visibleRules.length === 0 ? (
        <div className="flex flex-col items-center gap-3 rounded-control border border-dashed border-border-strong px-3 py-5 text-center text-control text-fg-muted">
          <p>{allRules.length === 0 ? t("conditionalFormat.noRules") : t("conditionalFormat.noRulesForSelection")}</p>
          <Button size="sm" variant="primary" aria-label={t("conditionalFormat.createFirstRule")} onClick={onNewRule}>
            {t("conditionalFormat.newRule")}
          </Button>
        </div>
      ) : (
        <ol className="flex flex-col gap-1.5">
          {visibleRules.map((rule) => {
            const ruleIndex = allRules.findIndex((candidate) => candidate.id === rule.id);
            return (
              <ConditionalFormatRuleListItem
                key={rule.id}
                rangeLabel={formatRuleTarget(rule)}
                rule={rule}
                ruleIndex={ruleIndex}
                rulesCount={allRules.length}
                selected={selectedRuleId === rule.id}
                summary={getRuleSummary(rule)}
                onDeleteRule={onDeleteRule}
                onDuplicateRule={onDuplicateRule}
                onEditRule={onEditRule}
                onMoveRule={onMoveRule}
              />
            );
          })}
        </ol>
      )}
    </section>
  );
}
