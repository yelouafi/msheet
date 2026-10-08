import type { RefObject } from "react";
import type { ConditionalFormatRuleReadView } from "./spreadsheet-ui-session";
import { ConditionalFormatRuleListItem } from "./conditional-format-rule-list-item";
import { ConditionalFormatRulesActionsMenu } from "./conditional-format-rules-actions-menu";
import { useConditionalFormatUiStrings } from "./conditional-format-ui-language";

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
  rulesMenuRef: RefObject<HTMLDivElement | null>;
  formatRuleTarget: (rule: ConditionalFormatRuleReadView) => string;
  getRuleSummary: (rule: ConditionalFormatRuleReadView) => string;
  onNewRule: () => void;
  onToggleRulesMenu: () => void;
  onClearSelectedRules: () => void;
  onClearAllRules: () => void;
  onRuleScopeChange: (scope: ConditionalFormatRuleScope) => void;
  onEditRule: (rule: ConditionalFormatRuleReadView) => void;
  onMoveRule: (ruleId: string, direction: "up" | "down") => void;
  onDuplicateRule: (ruleId: string) => void;
  onDeleteRule: (ruleId: string) => void;
}

export function ConditionalFormatRulesList({
  allRules,
  visibleRules,
  selectedRuleId,
  ruleScope,
  rulesMenuOpen,
  rulesMenuAvailability,
  rulesMenuRef,
  formatRuleTarget,
  getRuleSummary,
  onNewRule,
  onToggleRulesMenu,
  onClearSelectedRules,
  onClearAllRules,
  onRuleScopeChange,
  onEditRule,
  onMoveRule,
  onDuplicateRule,
  onDeleteRule,
}: ConditionalFormatRulesListProps) {
  const { t } = useConditionalFormatUiStrings();

  return (
    <section className="px-4 py-4">
      <div className="mb-2 flex items-center justify-between">
        <h3 className="text-[13px] font-semibold text-gray-800">
          {t("conditionalFormat.rules")}
        </h3>
        <ConditionalFormatRulesActionsMenu
          rulesCount={allRules.length}
          rulesMenuAvailability={rulesMenuAvailability}
          rulesMenuOpen={rulesMenuOpen}
          rulesMenuRef={rulesMenuRef}
          onClearAllRules={onClearAllRules}
          onClearSelectedRules={onClearSelectedRules}
          onNewRule={onNewRule}
          onToggleRulesMenu={onToggleRulesMenu}
        />
      </div>
      <select
        className="mb-3 h-8 w-full rounded-md border border-gray-300 bg-white px-2 text-[13px] text-gray-800"
        value={ruleScope}
        onChange={(event) => {
          const nextScope = event.target.value === "selection" ? "selection" : "worksheet";
          onRuleScopeChange(nextScope);
        }}
        aria-label={t("conditionalFormat.ruleScope")}
      >
        <option value="selection">{t("conditionalFormat.ruleScopeSelection")}</option>
        <option value="worksheet">{t("conditionalFormat.ruleScopeWorksheet")}</option>
      </select>
      {visibleRules.length === 0 ? (
        <div className="rounded-md border border-dashed border-gray-300 px-3 py-5 text-center text-[13px] text-gray-500">
          <p>
            {allRules.length === 0
              ? t("conditionalFormat.noRules")
              : t("conditionalFormat.noRulesForSelection")}
          </p>
          <button
            type="button"
            aria-label={t("conditionalFormat.createFirstRule")}
            className="mt-3 rounded-md bg-blue-600 px-3 py-1.5 text-[12px] font-medium text-white hover:bg-blue-700"
            onClick={onNewRule}
          >
            {t("conditionalFormat.newRule")}
          </button>
        </div>
      ) : (
        <ol className="space-y-1.5">
          {visibleRules.map((rule) => {
            const summary = getRuleSummary(rule);
            const rangeLabel = formatRuleTarget(rule);
            const ruleIndex = allRules.findIndex((candidate) => candidate.id === rule.id);
            const selected = selectedRuleId === rule.id;

            return (
              <ConditionalFormatRuleListItem
                key={rule.id}
                rangeLabel={rangeLabel}
                rule={rule}
                ruleIndex={ruleIndex}
                rulesCount={allRules.length}
                selected={selected}
                summary={summary}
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
