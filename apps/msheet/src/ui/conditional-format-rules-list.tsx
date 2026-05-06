import type { RefObject } from "react";
import type { ConditionalFormatRule } from "./spreadsheet-ui-session";
import {
  DEFAULT_DATA_BAR_AXIS_COLOR,
  DEFAULT_DATA_BAR_NEGATIVE_COLOR,
} from "./conditional-format-visual-model";
import { formatRuleRanges } from "./conditional-format-rule-ranges";
import {
  AddIcon,
  ChevronDownIcon,
  CopyIcon,
  DeleteIcon,
  MoveDownIcon,
  MoveUpIcon,
} from "./icons";
import { useUiStrings } from "./ui-i18n";

export type ConditionalFormatRuleScope = "worksheet" | "selection";

interface ConditionalFormatRulesListProps {
  allRules: ConditionalFormatRule[];
  visibleRules: ConditionalFormatRule[];
  selectedRuleId: string | null;
  ruleScope: ConditionalFormatRuleScope;
  rangeSeparator: string;
  rulesMenuOpen: boolean;
  rulesMenuAvailability: {
    clearSelected: boolean;
    clearAll: boolean;
  };
  rulesMenuRef: RefObject<HTMLDivElement | null>;
  getRuleSummary: (rule: ConditionalFormatRule) => string;
  onNewRule: () => void;
  onToggleRulesMenu: () => void;
  onClearSelectedRules: () => void;
  onClearAllRules: () => void;
  onRuleScopeChange: (scope: ConditionalFormatRuleScope) => void;
  onEditRule: (rule: ConditionalFormatRule) => void;
  onMoveRule: (ruleId: string, direction: "up" | "down") => void;
  onDuplicateRule: (ruleId: string) => void;
  onDeleteRule: (ruleId: string) => void;
}

export function ConditionalFormatRulesList({
  allRules,
  visibleRules,
  selectedRuleId,
  ruleScope,
  rangeSeparator,
  rulesMenuOpen,
  rulesMenuAvailability,
  rulesMenuRef,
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
  const { t } = useUiStrings();

  return (
    <section className="px-4 py-4">
      <div className="mb-2 flex items-center justify-between">
        <h3 className="text-[13px] font-semibold text-gray-800">
          {t("conditionalFormat.rules")}
        </h3>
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
              disabled={allRules.length === 0}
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
          {allRules.length === 0
            ? t("conditionalFormat.noRules")
            : t("conditionalFormat.noRulesForSelection")}
        </div>
      ) : (
        <ol className="space-y-1.5">
          {visibleRules.map((rule) => {
            const summary = getRuleSummary(rule);
            const rangeLabel = t("conditionalFormat.rangeLabel", {
              range: formatRuleRanges(rule, rangeSeparator),
            });
            const ruleIndex = allRules.findIndex((candidate) => candidate.id === rule.id);
            const selected = selectedRuleId === rule.id;
            const textPreviewDecoration = [
              rule.format.underline ? "underline" : "",
              rule.format.strikethrough ? "line-through" : "",
            ].filter(Boolean).join(" ") || undefined;
            const hasTextPreview = rule.format.textColor
              || rule.format.bold
              || rule.format.italic
              || rule.format.underline
              || rule.format.strikethrough;

            return (
              <li
                key={rule.id}
                className={`rounded-md border ${
                  selected ? "border-blue-300 bg-blue-50" : "border-gray-200 bg-white"
                }`}
              >
                <div className="flex items-center gap-1.5 p-1.5">
                  <button
                    type="button"
                    className="min-w-0 flex-1 rounded px-1.5 py-1 text-left hover:bg-gray-50 focus:outline-none focus:ring-2 focus:ring-blue-500"
                    onClick={() => onEditRule(rule)}
                    aria-label={t("conditionalFormat.editRuleAction", { summary })}
                    title={t("conditionalFormat.editRuleAction", { summary })}
                  >
                    <div className="flex items-center gap-2">
                      <div className="min-w-0 flex-1">
                        <div className="truncate text-[13px] font-medium leading-4 text-gray-900">
                          {summary}
                        </div>
                        <div className="truncate text-[11px] leading-4 text-gray-500">
                          {rangeLabel}
                        </div>
                      </div>
                      <div className="flex shrink-0 items-center gap-1">
                        {rule.condition.type === "colorScale" ? (
                          <span
                            className="h-3.5 w-8 rounded border border-gray-300"
                            style={{
                              background: rule.condition.midColor
                                ? `linear-gradient(90deg, ${rule.condition.minColor}, ${rule.condition.midColor}, ${rule.condition.maxColor})`
                                : `linear-gradient(90deg, ${rule.condition.minColor}, ${rule.condition.maxColor})`,
                            }}
                            aria-hidden="true"
                          />
                        ) : rule.condition.type === "dataBar" ? (
                          <span
                            className="relative h-3.5 w-8 overflow-hidden rounded border border-gray-300 bg-white"
                            aria-hidden="true"
                          >
                            <span
                              className="absolute left-0 top-0 h-full w-2.5"
                              style={{
                                backgroundColor: rule.condition.negativeColor ?? DEFAULT_DATA_BAR_NEGATIVE_COLOR,
                              }}
                            />
                            <span
                              className="absolute left-1/2 top-0 h-full w-px"
                              style={{
                                backgroundColor: rule.condition.axisColor ?? DEFAULT_DATA_BAR_AXIS_COLOR,
                              }}
                            />
                            <span
                              className="absolute left-1/2 top-0 h-full w-3.5"
                              style={{ backgroundColor: rule.condition.color }}
                            />
                          </span>
                        ) : rule.format.bgColor ? (
                          <span
                            className="h-3.5 w-3.5 rounded border border-gray-300"
                            style={{ backgroundColor: rule.format.bgColor }}
                            aria-hidden="true"
                          />
                        ) : null}
                        {hasTextPreview ? (
                          <span
                            className="text-[12px] leading-none"
                            style={{
                              color: rule.format.textColor ?? "#374151",
                              fontWeight: rule.format.bold ? 700 : 500,
                              fontStyle: rule.format.italic ? "italic" : undefined,
                              textDecorationLine: textPreviewDecoration,
                            }}
                            aria-hidden="true"
                          >
                            A
                          </span>
                        ) : null}
                      </div>
                    </div>
                  </button>
                  <div className="flex shrink-0 items-center gap-0.5">
                    <button
                      type="button"
                      className="flex h-6 w-6 items-center justify-center rounded-md text-gray-600 hover:bg-gray-100 disabled:cursor-not-allowed disabled:text-gray-300"
                      onClick={() => onMoveRule(rule.id, "up")}
                      disabled={ruleIndex <= 0}
                      aria-label={t("conditionalFormat.moveRuleUpAction", { summary })}
                      title={t("conditionalFormat.moveRuleUpAction", { summary })}
                    >
                      <MoveUpIcon />
                    </button>
                    <button
                      type="button"
                      className="flex h-6 w-6 items-center justify-center rounded-md text-gray-600 hover:bg-gray-100 disabled:cursor-not-allowed disabled:text-gray-300"
                      onClick={() => onMoveRule(rule.id, "down")}
                      disabled={ruleIndex < 0 || ruleIndex === allRules.length - 1}
                      aria-label={t("conditionalFormat.moveRuleDownAction", { summary })}
                      title={t("conditionalFormat.moveRuleDownAction", { summary })}
                    >
                      <MoveDownIcon />
                    </button>
                    <button
                      type="button"
                      className="flex h-6 w-6 items-center justify-center rounded-md text-gray-600 hover:bg-gray-100"
                      onClick={() => onDuplicateRule(rule.id)}
                      aria-label={t("conditionalFormat.duplicateRuleAction", { summary })}
                      title={t("conditionalFormat.duplicateRuleAction", { summary })}
                    >
                      <CopyIcon />
                    </button>
                    <button
                      type="button"
                      className="flex h-6 w-6 items-center justify-center rounded-md text-gray-600 hover:bg-gray-100"
                      onClick={() => onDeleteRule(rule.id)}
                      aria-label={t("conditionalFormat.deleteRuleAction", { summary })}
                      title={t("conditionalFormat.deleteRuleAction", { summary })}
                    >
                      <DeleteIcon />
                    </button>
                  </div>
                </div>
              </li>
            );
          })}
        </ol>
      )}
    </section>
  );
}
