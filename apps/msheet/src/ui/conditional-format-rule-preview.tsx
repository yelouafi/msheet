import type { ConditionalFormatRuleReadView } from "./spreadsheet-ui-session";
import {
  DEFAULT_DATA_BAR_AXIS_COLOR,
  DEFAULT_DATA_BAR_NEGATIVE_COLOR,
} from "./conditional-format-visual-model";
import { ConditionalFormatIconSetPreview } from "./conditional-format-icon-set-preview";

interface ConditionalFormatRulePreviewProps {
  rule: ConditionalFormatRuleReadView;
}

export function ConditionalFormatRulePreview({
  rule,
}: ConditionalFormatRulePreviewProps) {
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
    <div className="flex shrink-0 items-center gap-1">
      {rule.condition.type === "colorScale" ? (
        <span
          className="h-3.5 w-8 rounded border border-border-strong"
          style={{
            background: rule.condition.midColor
              ? `linear-gradient(90deg, ${rule.condition.minColor}, ${rule.condition.midColor}, ${rule.condition.maxColor})`
              : `linear-gradient(90deg, ${rule.condition.minColor}, ${rule.condition.maxColor})`,
          }}
          aria-hidden="true"
        />
      ) : rule.condition.type === "dataBar" ? (
        <span
          className="relative h-3.5 w-8 overflow-hidden rounded border border-border-strong bg-surface"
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
      ) : rule.condition.type === "iconSet" ? (
        <ConditionalFormatIconSetPreview
          iconSet={rule.condition.iconSet}
          reverse={rule.condition.reverse}
          className="gap-0.5"
        />
      ) : rule.format.bgColor ? (
        <span
          className="h-3.5 w-3.5 rounded border border-border-strong"
          style={{ backgroundColor: rule.format.bgColor }}
          aria-hidden="true"
        />
      ) : null}
      {hasTextPreview ? (
        <span
          className="text-control leading-none"
          style={{
            color: rule.format.textColor ?? "var(--color-fg-secondary)",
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
  );
}
