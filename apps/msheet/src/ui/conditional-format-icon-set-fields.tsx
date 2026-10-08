import type { FocusEvent } from "react";
import type { ConditionalFormatIconSetId } from "./spreadsheet-ui-session";
import type { ConditionalFormatReferenceTarget } from "./conditional-format-reference-target";
import {
  ICON_SET_THRESHOLD_OPTIONS,
  type ColorScaleStopType,
} from "./conditional-format-visual-model";
import { ConditionalFormatStopControl } from "./conditional-format-stop-control";
import { ConditionalFormatIconGlyph } from "./conditional-format-icon-set-preview";
import { ConditionalFormatIconSetPicker } from "./conditional-format-icon-set-picker";
import { useConditionalFormatUiStrings } from "./conditional-format-ui-language";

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
  pickingReferenceTarget: ConditionalFormatReferenceTarget | null;
  toggleReferencePicking: (target: ConditionalFormatReferenceTarget) => void;
}

export function ConditionalFormatIconSetFields(props: Props) {
  const { t } = useConditionalFormatUiStrings();
  const displayIconIndices: Array<0 | 1 | 2> = props.iconSetReverse
    ? [0, 1, 2]
    : [2, 1, 0];
  const formatThresholdLabel = (value: string) => {
    const trimmed = value.trim();
    return /^[=+]/.test(trimmed)
      ? t("conditionalFormat.stopFormula")
      : trimmed || "—";
  };
  const highValueLabel = formatThresholdLabel(props.highValue);
  const lowValueLabel = formatThresholdLabel(props.lowValue);

  return (
    <>
      <div className="block">
        <span className="mb-1 block text-[13px] font-medium text-gray-700">
          {t("conditionalFormat.iconSetStyle")}
        </span>
        <ConditionalFormatIconSetPicker
          value={props.iconSet}
          onChange={props.setIconSet}
          onFocus={props.clearReferenceTarget}
        />
      </div>
      <div>
        <span className="mb-1.5 block text-[13px] font-medium text-gray-700">
          {t("conditionalFormat.iconSetOptions")}
        </span>
        <div className="space-y-1.5">
          <label className="flex items-center gap-2 text-[13px] text-gray-700">
            <input data-testid="conditional-format-icon-set-reverse" type="checkbox" checked={props.iconSetReverse} onFocus={props.clearReferenceTarget} onChange={(event) => props.setIconSetReverse(event.currentTarget.checked)} />
            <span>{t("conditionalFormat.reverseIconOrder")}</span>
          </label>
          <label className="flex items-center gap-2 text-[13px] text-gray-700">
            <input data-testid="conditional-format-icon-set-show-icon-only" type="checkbox" checked={!props.iconSetShowValue} onFocus={props.clearReferenceTarget} onChange={(event) => props.setIconSetShowValue(!event.currentTarget.checked)} />
            <span>{t("conditionalFormat.showIconOnly")}</span>
          </label>
        </div>
      </div>
      <div className="border-t border-blue-100 pt-3">
        <div className="mb-1 grid grid-cols-[48px_minmax(0,1fr)] gap-2 text-[10px] font-semibold uppercase tracking-wide text-gray-500">
          <span>{t("conditionalFormat.iconSetDisplay")}</span>
          <span className="grid grid-cols-[minmax(0,1fr)_100px] gap-1.5">
            <span>{t("conditionalFormat.iconSetValue")}</span>
            <span>{t("conditionalFormat.iconSetType")}</span>
          </span>
        </div>
        <div className="space-y-1.5">
          <div data-testid="conditional-format-icon-condition-high" className="grid grid-cols-[48px_minmax(0,1fr)] gap-2 rounded-md border border-gray-200 bg-white p-1.5">
            <span className="flex h-7 w-8 items-center justify-center rounded bg-gray-100">
              <ConditionalFormatIconGlyph iconSet={props.iconSet} iconIndex={displayIconIndices[0]!} className="h-4 w-4" />
            </span>
            <div className="min-w-0">
              <div className="mb-1 text-[11px] text-gray-600">
                {t("conditionalFormat.iconSetWhenAtLeast")}
              </div>
              <ConditionalFormatStopControl
                target="max"
                layout="inline"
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
                pickingReferenceTarget={props.pickingReferenceTarget}
                toggleReferencePicking={props.toggleReferencePicking}
              />
            </div>
          </div>
          <div data-testid="conditional-format-icon-condition-middle" className="grid grid-cols-[48px_minmax(0,1fr)] gap-2 rounded-md border border-gray-200 bg-white p-1.5">
            <span className="flex h-7 w-8 items-center justify-center rounded bg-gray-100">
              <ConditionalFormatIconGlyph iconSet={props.iconSet} iconIndex={displayIconIndices[1]!} className="h-4 w-4" />
            </span>
            <div className="min-w-0">
              <div className="mb-1 text-[11px] text-gray-600">
                {t("conditionalFormat.iconSetWhenBelowAndAtLeast", { value: highValueLabel })}
              </div>
              <ConditionalFormatStopControl
                target="min"
                layout="inline"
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
                pickingReferenceTarget={props.pickingReferenceTarget}
                toggleReferencePicking={props.toggleReferencePicking}
              />
            </div>
          </div>
          <div data-testid="conditional-format-icon-condition-low" className="grid min-h-[42px] grid-cols-[48px_minmax(0,1fr)] items-center gap-2 rounded-md border border-gray-200 bg-white p-1.5">
            <span className="flex h-7 w-8 items-center justify-center rounded bg-gray-100">
              <ConditionalFormatIconGlyph iconSet={props.iconSet} iconIndex={displayIconIndices[2]!} className="h-4 w-4" />
            </span>
            <span className="text-[11px] text-gray-600">
              {t("conditionalFormat.iconSetWhenBelow", { value: lowValueLabel })}
            </span>
          </div>
        </div>
      </div>
    </>
  );
}
