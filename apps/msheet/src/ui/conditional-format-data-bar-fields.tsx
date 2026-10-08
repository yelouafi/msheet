import type { FocusEvent } from "react";
import {
  MAX_COLOR_SCALE_STOP_OPTIONS,
  MIN_COLOR_SCALE_STOP_OPTIONS,
  type ColorScaleStopType,
} from "./conditional-format-visual-model";
import type { ConditionalFormatReferenceTarget } from "./conditional-format-reference-target";
import { ConditionalFormatStopControl } from "./conditional-format-stop-control";
import { useConditionalFormatUiStrings } from "./conditional-format-ui-language";

type ReferenceInputTarget = ConditionalFormatReferenceTarget;

interface ConditionalFormatDataBarFieldsProps {
  dataBarAxisColor: string;
  dataBarColor: string;
  dataBarNegativeColor: string;
  dataBarShowValue: boolean;
  maxStopInvalid: boolean;
  maxStopType: ColorScaleStopType;
  maxStopValue: string;
  minStopInvalid: boolean;
  minStopType: ColorScaleStopType;
  minStopValue: string;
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
  setDataBarAxisColor: (value: string) => void;
  setDataBarColor: (value: string) => void;
  setDataBarNegativeColor: (value: string) => void;
  setDataBarShowValue: (value: boolean) => void;
  setMaxStopValue: (value: string) => void;
  setMinStopValue: (value: string) => void;
}

export function ConditionalFormatDataBarFields({
  dataBarAxisColor,
  dataBarColor,
  dataBarNegativeColor,
  dataBarShowValue,
  maxStopInvalid,
  maxStopType,
  maxStopValue,
  minStopInvalid,
  minStopType,
  minStopValue,
  clearReferenceTarget,
  focusReferenceTarget,
  getReferenceInputClass,
  handleReferenceInputActivity,
  handleReferenceInputChange,
  registerReferenceInput,
  selectColorScaleStopType,
  setDataBarAxisColor,
  setDataBarColor,
  setDataBarNegativeColor,
  setDataBarShowValue,
  setMaxStopValue,
  setMinStopValue,
}: ConditionalFormatDataBarFieldsProps) {
  const { t } = useConditionalFormatUiStrings();

  return (
    <>
      <div className="grid grid-cols-2 gap-3">
        <ConditionalFormatStopControl
          target="min"
          label={t("conditionalFormat.minValue")}
          typeLabel={t("conditionalFormat.minValueType")}
          stopType={minStopType}
          value={minStopValue}
          invalid={minStopInvalid}
          options={MIN_COLOR_SCALE_STOP_OPTIONS}
          setValue={setMinStopValue}
          clearReferenceTarget={clearReferenceTarget}
          focusReferenceTarget={focusReferenceTarget}
          getReferenceInputClass={getReferenceInputClass}
          handleReferenceInputActivity={handleReferenceInputActivity}
          handleReferenceInputChange={handleReferenceInputChange}
          registerReferenceInput={registerReferenceInput}
          selectColorScaleStopType={selectColorScaleStopType}
        />
        <ConditionalFormatStopControl
          target="max"
          label={t("conditionalFormat.maxValue")}
          typeLabel={t("conditionalFormat.maxValueType")}
          stopType={maxStopType}
          value={maxStopValue}
          invalid={maxStopInvalid}
          options={MAX_COLOR_SCALE_STOP_OPTIONS}
          setValue={setMaxStopValue}
          clearReferenceTarget={clearReferenceTarget}
          focusReferenceTarget={focusReferenceTarget}
          getReferenceInputClass={getReferenceInputClass}
          handleReferenceInputActivity={handleReferenceInputActivity}
          handleReferenceInputChange={handleReferenceInputChange}
          registerReferenceInput={registerReferenceInput}
          selectColorScaleStopType={selectColorScaleStopType}
        />
      </div>
      <div className="grid grid-cols-3 gap-2">
        <label className="block">
          <span className="mb-1 block text-[13px] font-medium text-gray-700">
            {t("conditionalFormat.barColor")}
          </span>
          <input
            type="color"
            className="h-[32px] w-full rounded-md border border-gray-300 bg-white px-1 py-1"
            value={dataBarColor}
            onFocus={clearReferenceTarget}
            onChange={(event) => setDataBarColor(event.target.value)}
            aria-label={t("conditionalFormat.barColor")}
          />
        </label>
        <label className="block">
          <span className="mb-1 block text-[13px] font-medium text-gray-700">
            {t("conditionalFormat.negativeBarColor")}
          </span>
          <input
            type="color"
            className="h-[32px] w-full rounded-md border border-gray-300 bg-white px-1 py-1"
            value={dataBarNegativeColor}
            onFocus={clearReferenceTarget}
            onChange={(event) => setDataBarNegativeColor(event.target.value)}
            aria-label={t("conditionalFormat.negativeBarColor")}
          />
        </label>
        <label className="block">
          <span className="mb-1 block text-[13px] font-medium text-gray-700">
            {t("conditionalFormat.axisColor")}
          </span>
          <input
            type="color"
            className="h-[32px] w-full rounded-md border border-gray-300 bg-white px-1 py-1"
            value={dataBarAxisColor}
            onFocus={clearReferenceTarget}
            onChange={(event) => setDataBarAxisColor(event.target.value)}
            aria-label={t("conditionalFormat.axisColor")}
          />
        </label>
      </div>
      <label className="flex items-center gap-2 text-[13px] font-medium text-gray-700">
        <input
          type="checkbox"
          className="h-4 w-4 rounded border-gray-300 text-blue-600"
          checked={dataBarShowValue}
          onFocus={clearReferenceTarget}
          onChange={(event) => setDataBarShowValue(event.target.checked)}
        />
        <span>{t("conditionalFormat.showValue")}</span>
      </label>
      <div className="rounded-md border border-gray-200 bg-white px-2 py-2">
        <div className="relative h-6 overflow-hidden rounded-sm border border-gray-200 bg-white">
          <div
            className="absolute left-0 top-0 h-full"
            style={{ width: "36%", backgroundColor: dataBarNegativeColor }}
          />
          <div
            className="absolute left-1/2 top-0 h-full w-px"
            style={{ backgroundColor: dataBarAxisColor }}
          />
          <div
            className="absolute left-1/2 top-0 h-full"
            style={{ width: "42%", backgroundColor: dataBarColor }}
          />
          {dataBarShowValue ? (
            <div className="relative z-[1] flex h-full items-center px-2 text-[13px] font-medium text-gray-900">
              {t("conditionalFormat.preview")}
            </div>
          ) : null}
        </div>
      </div>
    </>
  );
}
