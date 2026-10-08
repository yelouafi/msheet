import type { Dispatch, FocusEvent, SetStateAction } from "react";
import {
  MAX_COLOR_SCALE_STOP_OPTIONS,
  MID_COLOR_SCALE_STOP_OPTIONS,
  MIN_COLOR_SCALE_STOP_OPTIONS,
  type ColorScaleStopType,
} from "./conditional-format-visual-model";
import type { ConditionalFormatReferenceTarget } from "./conditional-format-reference-target";
import { ConditionalFormatStopControl } from "./conditional-format-stop-control";
import { useConditionalFormatUiStrings } from "./conditional-format-ui-language";

type ReferenceInputTarget = ConditionalFormatReferenceTarget;

interface ConditionalFormatColorScaleFieldsProps {
  colorScaleStops: "2" | "3";
  maxColor: string;
  maxStopInvalid: boolean;
  maxStopType: ColorScaleStopType;
  maxStopValue: string;
  midColor: string;
  midStopInvalid: boolean;
  midStopType: ColorScaleStopType;
  midStopValue: string;
  minColor: string;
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
  setColorScaleStops: Dispatch<SetStateAction<"2" | "3">>;
  setMaxColor: (value: string) => void;
  setMaxStopValue: (value: string) => void;
  setMidColor: (value: string) => void;
  setMidStopValue: (value: string) => void;
  setMinColor: (value: string) => void;
  setMinStopValue: (value: string) => void;
}

export function ConditionalFormatColorScaleFields({
  colorScaleStops,
  maxColor,
  maxStopInvalid,
  maxStopType,
  maxStopValue,
  midColor,
  midStopInvalid,
  midStopType,
  midStopValue,
  minColor,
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
  setColorScaleStops,
  setMaxColor,
  setMaxStopValue,
  setMidColor,
  setMidStopValue,
  setMinColor,
  setMinStopValue,
}: ConditionalFormatColorScaleFieldsProps) {
  const { t } = useConditionalFormatUiStrings();

  return (
    <>
      <div
        className="grid grid-cols-2 rounded-md border border-gray-300 bg-gray-50 p-0.5"
        role="group"
        aria-label={t("conditionalFormat.colorScaleStops")}
      >
        {(["2", "3"] as const).map((stopCount) => (
          <button
            key={stopCount}
            type="button"
            className={`h-[28px] rounded px-2 text-[12px] font-medium ${
              colorScaleStops === stopCount
                ? "bg-white text-blue-700 shadow-sm"
                : "text-gray-600 hover:bg-white/70"
            }`}
            onClick={() => {
              clearReferenceTarget();
              setColorScaleStops(stopCount);
            }}
            aria-pressed={colorScaleStops === stopCount}
          >
            {stopCount === "2"
              ? t("conditionalFormat.twoColorScale")
              : t("conditionalFormat.threeColorScale")}
          </button>
        ))}
      </div>
      <div className={colorScaleStops === "3" ? "grid grid-cols-3 gap-2" : "grid grid-cols-2 gap-3"}>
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
        {colorScaleStops === "3" ? (
          <ConditionalFormatStopControl
            target="mid"
            label={t("conditionalFormat.midValue")}
            typeLabel={t("conditionalFormat.midValueType")}
            stopType={midStopType}
            value={midStopValue}
            invalid={midStopInvalid}
            options={MID_COLOR_SCALE_STOP_OPTIONS}
            setValue={setMidStopValue}
            clearReferenceTarget={clearReferenceTarget}
            focusReferenceTarget={focusReferenceTarget}
            getReferenceInputClass={getReferenceInputClass}
            handleReferenceInputActivity={handleReferenceInputActivity}
            handleReferenceInputChange={handleReferenceInputChange}
            registerReferenceInput={registerReferenceInput}
            selectColorScaleStopType={selectColorScaleStopType}
          />
        ) : null}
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
      <div className={colorScaleStops === "3" ? "grid grid-cols-3 gap-2" : "grid grid-cols-2 gap-3"}>
        <label className="block">
          <span className="mb-1 block text-[13px] font-medium text-gray-700">
            {t("conditionalFormat.minColor")}
          </span>
          <input
            type="color"
            className="h-[32px] w-full rounded-md border border-gray-300 bg-white px-1 py-1"
            value={minColor}
            onFocus={clearReferenceTarget}
            onChange={(event) => setMinColor(event.target.value)}
            aria-label={t("conditionalFormat.minColor")}
          />
        </label>
        {colorScaleStops === "3" ? (
          <label className="block">
            <span className="mb-1 block text-[13px] font-medium text-gray-700">
              {t("conditionalFormat.midColor")}
            </span>
            <input
              type="color"
              className="h-[32px] w-full rounded-md border border-gray-300 bg-white px-1 py-1"
              value={midColor}
              onFocus={clearReferenceTarget}
              onChange={(event) => setMidColor(event.target.value)}
              aria-label={t("conditionalFormat.midColor")}
            />
          </label>
        ) : null}
        <label className="block">
          <span className="mb-1 block text-[13px] font-medium text-gray-700">
            {t("conditionalFormat.maxColor")}
          </span>
          <input
            type="color"
            className="h-[32px] w-full rounded-md border border-gray-300 bg-white px-1 py-1"
            value={maxColor}
            onFocus={clearReferenceTarget}
            onChange={(event) => setMaxColor(event.target.value)}
            aria-label={t("conditionalFormat.maxColor")}
          />
        </label>
      </div>
      <div
        className="rounded-md border border-gray-200 px-3 py-2 text-[13px] font-medium text-gray-900"
        style={{
          background: colorScaleStops === "3"
            ? `linear-gradient(90deg, ${minColor}, ${midColor}, ${maxColor})`
            : `linear-gradient(90deg, ${minColor}, ${maxColor})`,
        }}
      >
        {t("conditionalFormat.preview")}
      </div>
    </>
  );
}
