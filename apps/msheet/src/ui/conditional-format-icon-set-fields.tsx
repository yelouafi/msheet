import type { FocusEvent } from "react";
import type { ConditionalFormatIconSetId } from "./spreadsheet-ui-session";
import type { ConditionalFormatReferenceTarget } from "./conditional-format-reference-target";
import {
  ICON_SET_THRESHOLD_OPTIONS,
  type ColorScaleStopType,
} from "./conditional-format-visual-model";
import { ConditionalFormatStopControl } from "./conditional-format-stop-control";
import { ConditionalFormatIconSetPreview } from "./conditional-format-icon-set-preview";
import { useUiStrings } from "./ui-i18n";

interface Props {
  iconSet: ConditionalFormatIconSetId;
  iconSetReverse: boolean;
  iconSetShowValue: boolean;
  lowInvalid: boolean;
  lowType: ColorScaleStopType;
  lowValue: string;
  highInvalid: boolean;
  highType: ColorScaleStopType;
  highValue: string;
  clearReferenceTarget: () => void;
  focusReferenceTarget: (target: ConditionalFormatReferenceTarget, event: FocusEvent<HTMLInputElement>) => void;
  getReferenceInputClass: (target: ConditionalFormatReferenceTarget, base: string, options?: { invalid?: boolean }) => string;
  handleReferenceInputActivity: (target: ConditionalFormatReferenceTarget) => (event: { currentTarget: HTMLInputElement }) => void;
  handleReferenceInputChange: (target: ConditionalFormatReferenceTarget, setter: (value: string) => void) => (event: { currentTarget: HTMLInputElement }) => void;
  registerReferenceInput: (target: ConditionalFormatReferenceTarget) => (node: HTMLInputElement | null) => void;
  selectColorScaleStopType: (target: "min" | "mid" | "max", stopType: ColorScaleStopType) => void;
  setIconSet: (value: ConditionalFormatIconSetId) => void;
  setIconSetReverse: (value: boolean) => void;
  setIconSetShowValue: (value: boolean) => void;
  setLowValue: (value: string) => void;
  setHighValue: (value: string) => void;
}

const ICON_SETS: ConditionalFormatIconSetId[] = [
  "3Arrows",
  "3ArrowsGray",
  "3TrafficLights1",
  "3TrafficLights2",
];

export function ConditionalFormatIconSetFields(props: Props) {
  const { t } = useUiStrings();
  const iconSetLabel = (iconSet: ConditionalFormatIconSetId) => t(
    iconSet === "3Arrows"
      ? "conditionalFormat.iconSet3Arrows"
      : iconSet === "3ArrowsGray"
        ? "conditionalFormat.iconSet3ArrowsGray"
        : iconSet === "3TrafficLights1"
          ? "conditionalFormat.iconSet3TrafficLights1"
          : "conditionalFormat.iconSet3TrafficLights2",
  );
  return (
    <>
      <label className="block">
        <span className="mb-1 block text-[13px] font-medium text-gray-700">
          {t("conditionalFormat.iconSetStyle")}
        </span>
        <select
          data-testid="conditional-format-icon-set-select"
          className="w-full rounded-md border border-gray-300 bg-white px-2 py-1.5 text-[13px]"
          value={props.iconSet}
          onFocus={props.clearReferenceTarget}
          onChange={(event) => props.setIconSet(event.currentTarget.value as ConditionalFormatIconSetId)}
        >
          {ICON_SETS.map((iconSet) => (
            <option key={iconSet} value={iconSet}>{iconSetLabel(iconSet)}</option>
          ))}
        </select>
      </label>
      <div className="grid grid-cols-2 gap-3">
        <ConditionalFormatStopControl
          target="min"
          label={t("conditionalFormat.iconSetLowThreshold")}
          typeLabel={t("conditionalFormat.iconSetLowThresholdType")}
          stopType={props.lowType}
          value={props.lowValue}
          invalid={props.lowInvalid}
          options={ICON_SET_THRESHOLD_OPTIONS}
          setValue={props.setLowValue}
          clearReferenceTarget={props.clearReferenceTarget}
          focusReferenceTarget={props.focusReferenceTarget}
          getReferenceInputClass={props.getReferenceInputClass}
          handleReferenceInputActivity={props.handleReferenceInputActivity}
          handleReferenceInputChange={props.handleReferenceInputChange}
          registerReferenceInput={props.registerReferenceInput}
          selectColorScaleStopType={props.selectColorScaleStopType}
        />
        <ConditionalFormatStopControl
          target="max"
          label={t("conditionalFormat.iconSetHighThreshold")}
          typeLabel={t("conditionalFormat.iconSetHighThresholdType")}
          stopType={props.highType}
          value={props.highValue}
          invalid={props.highInvalid}
          options={ICON_SET_THRESHOLD_OPTIONS}
          setValue={props.setHighValue}
          clearReferenceTarget={props.clearReferenceTarget}
          focusReferenceTarget={props.focusReferenceTarget}
          getReferenceInputClass={props.getReferenceInputClass}
          handleReferenceInputActivity={props.handleReferenceInputActivity}
          handleReferenceInputChange={props.handleReferenceInputChange}
          registerReferenceInput={props.registerReferenceInput}
          selectColorScaleStopType={props.selectColorScaleStopType}
        />
      </div>
      <div className="flex flex-wrap items-center gap-x-5 gap-y-2">
        <label className="flex items-center gap-2 text-[13px] font-medium text-gray-700">
          <input data-testid="conditional-format-icon-set-reverse" type="checkbox" checked={props.iconSetReverse} onFocus={props.clearReferenceTarget} onChange={(event) => props.setIconSetReverse(event.currentTarget.checked)} />
          <span>{t("conditionalFormat.reverseIconOrder")}</span>
        </label>
        <label className="flex items-center gap-2 text-[13px] font-medium text-gray-700">
          <input data-testid="conditional-format-icon-set-show-value" type="checkbox" checked={props.iconSetShowValue} onFocus={props.clearReferenceTarget} onChange={(event) => props.setIconSetShowValue(event.currentTarget.checked)} />
          <span>{t("conditionalFormat.showValue")}</span>
        </label>
      </div>
      <div className="flex min-h-9 items-center rounded-md border border-gray-200 bg-white px-3 py-2">
        <ConditionalFormatIconSetPreview iconSet={props.iconSet} reverse={props.iconSetReverse} className="gap-3" />
        {props.iconSetShowValue ? <span className="ml-3 text-[13px] text-gray-700">{t("conditionalFormat.preview")}</span> : null}
      </div>
    </>
  );
}
