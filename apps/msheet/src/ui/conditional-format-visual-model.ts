import type {
  ConditionalFormatColorScaleStop,
  ConditionalFormatIconSetThreshold,
} from "./spreadsheet-ui-session";
import type { ConditionalFormatFormulaInputService } from "./conditional-format-session-bridge";
import {
  isValidFormulaOperandInput,
  localizeConditionalFormulaForUi,
} from "./conditional-format-operand-input";

export type ColorScaleStopType = ConditionalFormatColorScaleStop["type"];

export const DEFAULT_COLOR_SCALE_MIN_COLOR = "#f8696b";
export const DEFAULT_COLOR_SCALE_MID_COLOR = "#ffeb84";
export const DEFAULT_COLOR_SCALE_MAX_COLOR = "#63be7b";
export const DEFAULT_DATA_BAR_COLOR = "#4f86f7";
export const DEFAULT_DATA_BAR_NEGATIVE_COLOR = "#ea4335";
export const DEFAULT_DATA_BAR_AXIS_COLOR = "#6b7280";

export const MIN_COLOR_SCALE_STOP_OPTIONS: ColorScaleStopType[] = [
  "min",
  "number",
  "percent",
  "percentile",
  "formula",
];

export const MID_COLOR_SCALE_STOP_OPTIONS: ColorScaleStopType[] = [
  "mid",
  "number",
  "percent",
  "percentile",
  "formula",
];

export const MAX_COLOR_SCALE_STOP_OPTIONS: ColorScaleStopType[] = [
  "max",
  "number",
  "percent",
  "percentile",
  "formula",
];

export const ICON_SET_THRESHOLD_OPTIONS: ColorScaleStopType[] = [
  "number",
  "percent",
  "percentile",
  "formula",
];

export function getColorScaleStopType(
  stop: ConditionalFormatColorScaleStop | undefined,
  fallback: Extract<ColorScaleStopType, "min" | "mid" | "max">,
): ColorScaleStopType {
  return stop?.type ?? fallback;
}

export function formatColorScaleStopValue(
  stop: ConditionalFormatColorScaleStop | ConditionalFormatIconSetThreshold | undefined,
  formulaInput: ConditionalFormatFormulaInputService,
): string {
  if (!stop) return "";
  switch (stop.type) {
    case "min":
    case "mid":
    case "max":
      return "";
    case "number":
    case "percent":
    case "percentile":
      return typeof stop.value === "number"
        ? String(stop.value)
        : localizeConditionalFormulaForUi(stop.value.formula, formulaInput);
    case "formula":
      return localizeConditionalFormulaForUi(stop.value.formula, formulaInput);
  }
}

export function isValidIconSetThresholdInput(
  stopType: ColorScaleStopType,
  value: string,
  formulaInput: ConditionalFormatFormulaInputService,
): boolean {
  if (!ICON_SET_THRESHOLD_OPTIONS.includes(stopType)) return false;
  const trimmed = value.trim();
  if (isValidFormulaOperandInput(trimmed, formulaInput)) return true;
  if (stopType === "formula") return false;

  const numeric = Number(trimmed);
  if (trimmed.length === 0 || !Number.isFinite(numeric)) return false;
  return stopType === "number" || (numeric >= 0 && numeric <= 100);
}

export function colorScaleStopNeedsValue(stopType: ColorScaleStopType): boolean {
  return stopType === "number"
    || stopType === "percent"
    || stopType === "percentile"
    || stopType === "formula";
}

export function isValidColorScaleStopInput(
  stopType: ColorScaleStopType,
  value: string,
  formulaInput: ConditionalFormatFormulaInputService,
): boolean {
  const trimmed = value.trim();
  switch (stopType) {
    case "min":
    case "mid":
    case "max":
      return true;
    case "number":
      return trimmed.length > 0 && Number.isFinite(Number(trimmed));
    case "percent":
    case "percentile":
    {
      const numeric = Number(trimmed);
      return trimmed.length > 0
        && Number.isFinite(numeric)
        && numeric >= 0
        && numeric <= 100;
    }
    case "formula":
      return isValidFormulaOperandInput(trimmed, formulaInput);
  }
}
