import {
  colorScaleStopNeedsValue,
  type ColorScaleStopType,
} from "./conditional-format-visual-model";
import { ConditionalFormatReferenceInput } from "./conditional-format-reference-input";
import type { ConditionalFormatReferenceEditing } from "./use-conditional-format-reference-editing";
import {useUiStrings} from "./kit/ui-language";

interface ConditionalFormatStopControlProps {
  invalid: boolean;
  label: string;
  layout?: "inline" | "stacked";
  options: ColorScaleStopType[];
  stopType: ColorScaleStopType;
  target: "min" | "mid" | "max";
  typeLabel: string;
  value: string;
  clearReferenceTarget: () => void;
  referenceEditing: ConditionalFormatReferenceEditing;
  selectColorScaleStopType: (
    target: "min" | "mid" | "max",
    stopType: ColorScaleStopType,
  ) => void;
  setValue: (value: string) => void;
}

/**
 * A color-scale, data-bar or icon-set stop: its type, and a value field that picks a formula reference from the grid.
 * A picked reference replaces a literal stop value (a number or percent) instead of extending it; a stop already
 * holding a formula gets the reference at its caret.
 */
export function ConditionalFormatStopControl({
  invalid,
  label,
  layout = "stacked",
  options,
  stopType,
  target,
  typeLabel,
  value,
  clearReferenceTarget,
  referenceEditing,
  selectColorScaleStopType,
  setValue,
}: ConditionalFormatStopControlProps) {
  const { t } = useUiStrings();
  const inputTarget = target === "min"
    ? "minStopValue"
    : target === "mid"
      ? "midStopValue"
      : "maxStopValue";
  const errorId = `conditional-format-${target}-stop-error`;

  const getOptionLabel = (option: ColorScaleStopType) => {
    switch (option) {
      case "min":
        return t("conditionalFormat.stopAutomaticMin");
      case "mid":
        return t("conditionalFormat.stopAutomaticMid");
      case "max":
        return t("conditionalFormat.stopAutomaticMax");
      case "number":
        return t("conditionalFormat.stopNumber");
      case "percent":
        return t("conditionalFormat.stopPercent");
      case "percentile":
        return t("conditionalFormat.stopPercentile");
      case "formula":
        return t("conditionalFormat.stopFormula");
    }
  };
  const typeControl = (
    <select
      className={`${layout === "inline" ? "h-7 px-1.5 text-control" : "h-[32px] px-2 text-body"} w-full rounded-md border border-border-strong bg-surface text-fg`}
      value={stopType}
      onFocus={clearReferenceTarget}
      onChange={(event) => selectColorScaleStopType(target, event.target.value as ColorScaleStopType)}
      aria-label={typeLabel}
    >
      {options.map((option) => (
        <option key={option} value={option}>
          {getOptionLabel(option)}
        </option>
      ))}
    </select>
  );
  const valueControl = colorScaleStopNeedsValue(stopType) ? (
    <ConditionalFormatReferenceInput
      ariaLabel={label}
      className={layout === "stacked" ? "mt-1" : undefined}
      editing={referenceEditing}
      monospace={stopType === "formula"}
      placeholder={stopType === "formula" ? "=" : undefined}
      size={layout === "inline" ? "xs" : "sm"}
      target={inputTarget}
      testId={`conditional-format-${target}-stop-value`}
      pickTestId={`conditional-format-${target}-stop-reference`}
      invalid={invalid}
      errorId={errorId}
      value={value}
      onValueChange={setValue}
    />
  ) : null;

  return (
    <div className="block">
      {layout === "stacked" ? (
        <span className="mb-1 block text-body font-medium text-fg-secondary">
          {label}
        </span>
      ) : null}
      <div className={layout === "inline" ? "grid grid-cols-[minmax(0,1fr)_100px] gap-1.5" : ""}>
        {layout === "inline" ? valueControl : typeControl}
        {layout === "inline" ? typeControl : valueControl}
      </div>
      {valueControl && invalid ? (
        <span id={errorId} className="mt-1 block text-control text-danger">
          {stopType === "formula"
            ? t("conditionalFormat.invalidFormula")
            : t("conditionalFormat.invalidNumberOperand")}
        </span>
      ) : null}
    </div>
  );
}
