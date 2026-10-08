import type { ConditionalFormatRuleReadView } from "./spreadsheet-ui-session";
import { ConditionalFormatRulePreview } from "./conditional-format-rule-preview";
import {
  CopyIcon,
  DeleteIcon,
  MoveDownIcon,
  MoveUpIcon,
} from "./icons";
import { useConditionalFormatUiStrings } from "./conditional-format-ui-language";

interface ConditionalFormatRuleListItemProps {
  rangeLabel: string;
  rule: ConditionalFormatRuleReadView;
  ruleIndex: number;
  rulesCount: number;
  selected: boolean;
  summary: string;
  onDeleteRule: (ruleId: string) => void;
  onDuplicateRule: (ruleId: string) => void;
  onEditRule: (rule: ConditionalFormatRuleReadView) => void;
  onMoveRule: (ruleId: string, direction: "up" | "down") => void;
}

export function ConditionalFormatRuleListItem({
  rangeLabel,
  rule,
  ruleIndex,
  rulesCount,
  selected,
  summary,
  onDeleteRule,
  onDuplicateRule,
  onEditRule,
  onMoveRule,
}: ConditionalFormatRuleListItemProps) {
  const { t } = useConditionalFormatUiStrings();

  return (
    <li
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
            <ConditionalFormatRulePreview rule={rule} />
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
            disabled={ruleIndex < 0 || ruleIndex === rulesCount - 1}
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
}
