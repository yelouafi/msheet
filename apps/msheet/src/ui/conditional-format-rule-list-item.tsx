import type { ConditionalFormatRuleReadView } from "./spreadsheet-ui-session";
import { ConditionalFormatRulePreview } from "./conditional-format-rule-preview";
import {
  CopyIcon,
  DeleteIcon,
  MoveDownIcon,
  MoveUpIcon,
} from "./icons";
import {IconButton} from "./kit/Button";
import {cx} from "./kit/class-names";
import {useUiStrings} from "./kit/ui-language";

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
  const { t } = useUiStrings();

  return (
    <li aria-current={selected || undefined}
      className={cx("flex items-center gap-1.5 rounded-control border p-1.5", selected ? "border-accent bg-accent-subtle" : "border-border bg-surface")}>
      <button
        type="button"
        className="flex min-w-0 flex-1 items-center gap-2 rounded-control px-1.5 py-1 text-left outline-none hover:bg-surface-hover focus-visible:ring-2 focus-visible:ring-focus/30"
        onClick={() => onEditRule(rule)}
        aria-label={t("conditionalFormat.editRuleAction", { summary })}
        title={t("conditionalFormat.editRuleAction", { summary })}
      >
        <span className="min-w-0 flex-1">
          <span className="block truncate text-control font-medium text-fg">{summary}</span>
          <span className="block truncate text-caption text-fg-muted">{rangeLabel}</span>
        </span>
        <ConditionalFormatRulePreview rule={rule} />
      </button>
      <div className="flex shrink-0 items-center gap-0.5">
        <IconButton size="sm" label={t("conditionalFormat.moveRuleUpAction", { summary })} disabled={ruleIndex <= 0}
          onClick={() => onMoveRule(rule.id, "up")}><MoveUpIcon /></IconButton>
        <IconButton size="sm" label={t("conditionalFormat.moveRuleDownAction", { summary })} disabled={ruleIndex < 0 || ruleIndex === rulesCount - 1}
          onClick={() => onMoveRule(rule.id, "down")}><MoveDownIcon /></IconButton>
        <IconButton size="sm" label={t("conditionalFormat.duplicateRuleAction", { summary })}
          onClick={() => onDuplicateRule(rule.id)}><CopyIcon /></IconButton>
        <IconButton size="sm" label={t("conditionalFormat.deleteRuleAction", { summary })}
          onClick={() => onDeleteRule(rule.id)}><DeleteIcon /></IconButton>
      </div>
    </li>
  );
}
