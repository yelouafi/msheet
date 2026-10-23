import type { Dispatch, SetStateAction } from "react";
import {
  MAX_COLOR_SCALE_STOP_OPTIONS,
  MID_COLOR_SCALE_STOP_OPTIONS,
  MIN_COLOR_SCALE_STOP_OPTIONS,
  type ColorScaleStopType,
} from "./conditional-format-visual-model";
import { ConditionalFormatStopControl } from "./conditional-format-stop-control";
import type { ConditionalFormatReferenceEditing } from "./use-conditional-format-reference-editing";
import {useUiStrings} from "./kit/ui-language";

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
  referenceEditing: ConditionalFormatReferenceEditing;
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
  referenceEditing,
  selectColorScaleStopType,
  setColorScaleStops,
  setMaxColor,
  setMaxStopValue,
  setMidColor,
  setMidStopValue,
  setMinColor,
  setMinStopValue,
}: ConditionalFormatColorScaleFieldsProps) {
  const { t } = useUiStrings();

  return (
    <>
      <div
        className="grid grid-cols-2 rounded-md border border-border-strong bg-surface-muted p-0.5"
        role="group"
        aria-label={t("conditionalFormat.colorScaleStops")}
      >
        {(["2", "3"] as const).map((stopCount) => (
          <button
            key={stopCount}
            type="button"
            className={`h-[28px] rounded px-2 text-control font-medium ${
              colorScaleStops === stopCount
                ? "bg-surface text-accent-hover shadow-sm"
                : "text-fg-secondary hover:bg-surface/70"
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
          referenceEditing={referenceEditing}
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
            referenceEditing={referenceEditing}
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
          referenceEditing={referenceEditing}
          selectColorScaleStopType={selectColorScaleStopType}
        />
      </div>
      <div className={colorScaleStops === "3" ? "grid grid-cols-3 gap-2" : "grid grid-cols-2 gap-3"}>
        <label className="block">
          <span className="mb-1 block text-body font-medium text-fg-secondary">
            {t("conditionalFormat.minColor")}
          </span>
          <input
            type="color"
            className="h-[32px] w-full rounded-md border border-border-strong bg-surface px-1 py-1"
            value={minColor}
            onFocus={clearReferenceTarget}
            onChange={(event) => setMinColor(event.target.value)}
            aria-label={t("conditionalFormat.minColor")}
          />
        </label>
        {colorScaleStops === "3" ? (
          <label className="block">
            <span className="mb-1 block text-body font-medium text-fg-secondary">
              {t("conditionalFormat.midColor")}
            </span>
            <input
              type="color"
              className="h-[32px] w-full rounded-md border border-border-strong bg-surface px-1 py-1"
              value={midColor}
              onFocus={clearReferenceTarget}
              onChange={(event) => setMidColor(event.target.value)}
              aria-label={t("conditionalFormat.midColor")}
            />
          </label>
        ) : null}
        <label className="block">
          <span className="mb-1 block text-body font-medium text-fg-secondary">
            {t("conditionalFormat.maxColor")}
          </span>
          <input
            type="color"
            className="h-[32px] w-full rounded-md border border-border-strong bg-surface px-1 py-1"
            value={maxColor}
            onFocus={clearReferenceTarget}
            onChange={(event) => setMaxColor(event.target.value)}
            aria-label={t("conditionalFormat.maxColor")}
          />
        </label>
      </div>
      <div
        className="rounded-md border border-border px-3 py-2 text-body font-medium text-fg"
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
