import type { FocusEvent } from "react";
import {
  colorScaleStopNeedsValue,
  type ColorScaleStopType,
} from "./conditional-format-visual-model";
import type { ConditionalFormatReferenceTarget } from "./conditional-format-reference-target";
import { useUiStrings } from "./ui-i18n";

type ReferenceInputTarget = ConditionalFormatReferenceTarget;
type StopReferenceInputTarget = Extract<
  ConditionalFormatReferenceTarget,
  "minStopValue" | "midStopValue" | "maxStopValue"
>;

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
  focusReferenceTarget: (
    target: ReferenceInputTarget,
    event: FocusEvent<HTMLInputElement>,
  ) => void;
  getReferenceInputClass: (
    target: ReferenceInputTarget,
    baseClassName: string,
    options?: { invalid?: boolean },
  ) => string;
  handleReferenceInputActivity: (
    target: ReferenceInputTarget,
  ) => (event: { currentTarget: HTMLInputElement }) => void;
  handleReferenceInputChange: (
    target: ReferenceInputTarget,
    setter: (value: string) => void,
  ) => (event: { currentTarget: HTMLInputElement }) => void;
  registerReferenceInput: (
    target: ReferenceInputTarget,
  ) => (node: HTMLInputElement | null) => void;
  selectColorScaleStopType: (
    target: "min" | "mid" | "max",
    stopType: ColorScaleStopType,
  ) => void;
  setValue: (value: string) => void;
}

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
  focusReferenceTarget,
  getReferenceInputClass,
  handleReferenceInputActivity,
  handleReferenceInputChange,
  registerReferenceInput,
  selectColorScaleStopType,
  setValue,
}: ConditionalFormatStopControlProps) {
  const { t } = useUiStrings();
  const inputTarget: StopReferenceInputTarget = target === "min"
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
      className="h-[32px] w-full rounded-md border border-gray-300 bg-white px-2 text-[13px] text-gray-800"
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
    <input
      type="text"
      ref={registerReferenceInput(inputTarget)}
      className={getReferenceInputClass(
        inputTarget,
        `${layout === "stacked" ? "mt-1 " : ""}h-[32px] w-full rounded-md border px-2 text-[13px] text-gray-800`,
        { invalid },
      )}
      value={value}
      onFocus={(event) => focusReferenceTarget(inputTarget, event)}
      onSelect={handleReferenceInputActivity(inputTarget)}
      onKeyUp={handleReferenceInputActivity(inputTarget)}
      onMouseUp={handleReferenceInputActivity(inputTarget)}
      onChange={handleReferenceInputChange(inputTarget, setValue)}
      aria-label={label}
      aria-invalid={invalid}
      aria-describedby={invalid ? errorId : undefined}
    />
  ) : null;

  return (
    <div className="block">
      {layout === "stacked" ? (
        <span className="mb-1 block text-[13px] font-medium text-gray-700">
          {label}
        </span>
      ) : null}
      <div className={layout === "inline" ? "grid grid-cols-[minmax(0,1fr)_112px] gap-2" : ""}>
        {layout === "inline" ? valueControl : typeControl}
        {layout === "inline" ? typeControl : valueControl}
      </div>
      {valueControl && invalid ? (
        <span id={errorId} className="mt-1 block text-[12px] text-red-600">
          {stopType === "formula"
            ? t("conditionalFormat.invalidFormula")
            : t("conditionalFormat.invalidNumberOperand")}
        </span>
      ) : null}
    </div>
  );
}
