import type { Dispatch, FocusEvent, SetStateAction } from "react";
import {
  formatDisplayFormatPreview,
  getPreviewCellForDisplayFormat,
  type CellFormat,
  type CellWrapStyle,
  type SpreadsheetSettings,
} from "./spreadsheet-ui-session";
import { ColorPickerButton } from "./ColorPickerButton";
import {
  ConditionalDisplayFormatPicker,
  ConditionalDropdown,
  ConditionalFontFamilyPicker,
  ConditionalFontSizeControls,
  ConditionalWrapPicker,
  FormatToolbarButton,
} from "./conditional-format-panel-controls";
import {
  DEFAULT_FILL_COLOR,
  DEFAULT_TEXT_COLOR,
  MAX_COLOR_SCALE_STOP_OPTIONS,
  MID_COLOR_SCALE_STOP_OPTIONS,
  MIN_COLOR_SCALE_STOP_OPTIONS,
  colorScaleStopNeedsValue,
  type ColorScaleStopType,
  type ConditionalFormatConditionOption,
  type ConditionalFormatReferenceTarget,
  type RulePickerGroupId,
} from "./conditional-format-panel-model";
import {
  AlignIcon,
  BoldIcon,
  FillColorIcon,
  ItalicIcon,
  StrikethroughIcon,
  TextColorIcon,
  UnderlineIcon,
  VerticalAlignIcon,
} from "./icons";
import { useUiStrings } from "./ui-i18n";

type ReferenceInputTarget = ConditionalFormatReferenceTarget;
type StopReferenceInputTarget = Extract<
  ConditionalFormatReferenceTarget,
  "minStopValue" | "midStopValue" | "maxStopValue"
>;

interface ConditionalFormatRuleFormFieldsProps {
  activeRuleFamilyId: RulePickerGroupId;
  colorScaleStops: "2" | "3";
  currencySymbol: string;
  customColors: string[];
  dataBarAxisColor: string;
  dataBarColor: string;
  dataBarNegativeColor: string;
  dataBarShowValue: boolean;
  dateOrderPreference: SpreadsheetSettings["dateOrderPreference"];
  dateValue: string;
  dateValueErrorVisible: boolean;
  decimalSeparator: string;
  displayFormat: string | undefined;
  fillColor: string | undefined;
  fontFamily: string | undefined;
  fontSize: number | undefined;
  formulaValue: string;
  formulaValueErrorVisible: boolean;
  functionLanguage: SpreadsheetSettings["functionLanguage"] | undefined;
  horizontalAlign: CellFormat["align"] | undefined;
  locale: string | undefined;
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
  needsColorScale: boolean;
  needsDataBar: boolean;
  needsDateValue: boolean;
  needsFormulaValue: boolean;
  needsNumericValue: boolean;
  needsRankedValue: boolean;
  needsSecondThreshold: boolean;
  needsTextValue: boolean;
  operator: ConditionalFormatConditionOption;
  rangeInvalid: boolean;
  rangeText: string;
  rankedMode: "count" | "percent";
  rankedValue: string;
  regularStyleOutputInvalid: boolean;
  ruleFamilyOptions: Array<{ value: RulePickerGroupId; label: string }>;
  ruleOptionChoices: Array<{ value: ConditionalFormatConditionOption; label: string }>;
  stopIfTrue: boolean;
  styleBold: boolean;
  styleItalic: boolean;
  styleStrikethrough: boolean;
  styleUnderline: boolean;
  textColor: string | undefined;
  textValue: string;
  textValueErrorVisible: boolean;
  thousandsSeparator: string;
  threshold: string;
  threshold2: string;
  threshold2ErrorVisible: boolean;
  thresholdErrorVisible: boolean;
  verticalAlign: CellFormat["verticalAlign"] | undefined;
  wrapStyle: CellWrapStyle | undefined;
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
  onRememberCustomColor: (color: string) => void;
  registerReferenceInput: (
    target: ReferenceInputTarget,
  ) => (node: HTMLInputElement | null) => void;
  selectColorScaleStopType: (
    target: "min" | "mid" | "max",
    stopType: ColorScaleStopType,
  ) => void;
  selectRuleFamily: (groupId: RulePickerGroupId) => void;
  selectRuleOperator: (operator: ConditionalFormatConditionOption) => void;
  setColorScaleStops: Dispatch<SetStateAction<"2" | "3">>;
  setDataBarAxisColor: (value: string) => void;
  setDataBarColor: (value: string) => void;
  setDataBarNegativeColor: (value: string) => void;
  setDataBarShowValue: (value: boolean) => void;
  setDateValue: (value: string) => void;
  setDisplayFormat: (value: string | undefined) => void;
  setFillColor: (value: string | undefined) => void;
  setFontFamily: (value: string | undefined) => void;
  setFontSize: (value: number | undefined) => void;
  setFormulaValue: (value: string) => void;
  setMaxColor: (value: string) => void;
  setMaxStopValue: (value: string) => void;
  setMidColor: (value: string) => void;
  setMidStopValue: (value: string) => void;
  setMinColor: (value: string) => void;
  setMinStopValue: (value: string) => void;
  setRankedMode: (value: "count" | "percent") => void;
  setRankedValue: (value: string) => void;
  setRangeText: (value: string) => void;
  setStopIfTrue: (value: boolean) => void;
  setStyleBold: Dispatch<SetStateAction<boolean>>;
  setStyleItalic: Dispatch<SetStateAction<boolean>>;
  setStyleStrikethrough: Dispatch<SetStateAction<boolean>>;
  setStyleUnderline: Dispatch<SetStateAction<boolean>>;
  setTextColor: (value: string | undefined) => void;
  setTextValue: (value: string) => void;
  setThreshold: (value: string) => void;
  setThreshold2: (value: string) => void;
  setWrapStyle: (value: CellWrapStyle | undefined) => void;
  toggleHorizontalAlign: (align: NonNullable<CellFormat["align"]>) => void;
  toggleVerticalAlign: (align: NonNullable<CellFormat["verticalAlign"]>) => void;
}

export function ConditionalFormatRuleFormFields({
  activeRuleFamilyId,
  colorScaleStops,
  currencySymbol,
  customColors,
  dataBarAxisColor,
  dataBarColor,
  dataBarNegativeColor,
  dataBarShowValue,
  dateOrderPreference,
  dateValue,
  dateValueErrorVisible,
  decimalSeparator,
  displayFormat,
  fillColor,
  fontFamily,
  fontSize,
  formulaValue,
  formulaValueErrorVisible,
  functionLanguage,
  horizontalAlign,
  locale,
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
  needsColorScale,
  needsDataBar,
  needsDateValue,
  needsFormulaValue,
  needsNumericValue,
  needsRankedValue,
  needsSecondThreshold,
  needsTextValue,
  operator,
  rangeInvalid,
  rangeText,
  rankedMode,
  rankedValue,
  regularStyleOutputInvalid,
  ruleFamilyOptions,
  ruleOptionChoices,
  stopIfTrue,
  styleBold,
  styleItalic,
  styleStrikethrough,
  styleUnderline,
  textColor,
  textValue,
  textValueErrorVisible,
  thousandsSeparator,
  threshold,
  threshold2,
  threshold2ErrorVisible,
  thresholdErrorVisible,
  verticalAlign,
  wrapStyle,
  clearReferenceTarget,
  focusReferenceTarget,
  getReferenceInputClass,
  handleReferenceInputActivity,
  handleReferenceInputChange,
  onRememberCustomColor,
  registerReferenceInput,
  selectColorScaleStopType,
  selectRuleFamily,
  selectRuleOperator,
  setColorScaleStops,
  setDataBarAxisColor,
  setDataBarColor,
  setDataBarNegativeColor,
  setDataBarShowValue,
  setDateValue,
  setDisplayFormat,
  setFillColor,
  setFontFamily,
  setFontSize,
  setFormulaValue,
  setMaxColor,
  setMaxStopValue,
  setMidColor,
  setMidStopValue,
  setMinColor,
  setMinStopValue,
  setRankedMode,
  setRankedValue,
  setRangeText,
  setStopIfTrue,
  setStyleBold,
  setStyleItalic,
  setStyleStrikethrough,
  setStyleUnderline,
  setTextColor,
  setTextValue,
  setThreshold,
  setThreshold2,
  setWrapStyle,
  toggleHorizontalAlign,
  toggleVerticalAlign,
}: ConditionalFormatRuleFormFieldsProps) {
  const { t } = useUiStrings();

  const renderValidationError = (id: string, message: string, invalid: boolean) => (
    invalid ? (
      <span id={id} className="mt-1 block text-[12px] text-red-600">
        {message}
      </span>
    ) : null
  );

  const getColorScaleStopOptionLabel = (stopType: ColorScaleStopType) => {
    switch (stopType) {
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

  const renderColorScaleStopControl = (
    target: "min" | "mid" | "max",
    label: string,
    typeLabel: string,
    stopType: ColorScaleStopType,
    value: string,
    invalid: boolean,
    options: ColorScaleStopType[],
    setValue: (value: string) => void,
  ) => {
    const inputTarget: StopReferenceInputTarget = target === "min"
      ? "minStopValue"
      : target === "mid"
        ? "midStopValue"
        : "maxStopValue";
    const errorId = `conditional-format-${target}-stop-error`;

    return (
      <div className="block">
        <span className="mb-1 block text-[13px] font-medium text-gray-700">
          {label}
        </span>
        <select
          className="h-[32px] w-full rounded-md border border-gray-300 bg-white px-2 text-[13px] text-gray-800"
          value={stopType}
          onFocus={clearReferenceTarget}
          onChange={(event) => selectColorScaleStopType(target, event.target.value as ColorScaleStopType)}
          aria-label={typeLabel}
        >
          {options.map((option) => (
            <option key={option} value={option}>
              {getColorScaleStopOptionLabel(option)}
            </option>
          ))}
        </select>
        {colorScaleStopNeedsValue(stopType) ? (
          <>
            <input
              type="text"
              ref={registerReferenceInput(inputTarget)}
              className={getReferenceInputClass(
                inputTarget,
                "mt-1 h-[32px] w-full rounded-md border px-2 text-[13px] text-gray-800",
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
            {renderValidationError(
              errorId,
              stopType === "formula"
                ? t("conditionalFormat.invalidFormula")
                : t("conditionalFormat.invalidNumberOperand"),
              invalid,
            )}
          </>
        ) : null}
      </div>
    );
  };

  const previewDisplay = displayFormat
    ? formatDisplayFormatPreview(
        getPreviewCellForDisplayFormat(
          displayFormat,
          currencySymbol,
          locale,
          dateOrderPreference,
        ),
        displayFormat,
        locale,
        dateOrderPreference,
        decimalSeparator,
        thousandsSeparator,
        functionLanguage,
      )
    : { text: t("conditionalFormat.preview") };

  return (
    <div className="space-y-3">
      <div className="space-y-3 rounded-md border border-slate-200 bg-slate-50/70 px-3 py-3 shadow-[inset_3px_0_0_rgba(100,116,139,0.28)]">
        <label className="block">
          <span className="mb-1 block text-[13px] font-medium text-gray-700">
            {t("conditionalFormat.applyToRange")}
          </span>
          <input
            type="text"
            ref={registerReferenceInput("applyRange")}
            className={getReferenceInputClass(
              "applyRange",
              "h-[32px] w-full rounded-md border px-2 text-[13px] text-gray-800",
              { invalid: rangeInvalid },
            )}
            value={rangeText}
            onFocus={(event) => focusReferenceTarget("applyRange", event)}
            onSelect={handleReferenceInputActivity("applyRange")}
            onKeyUp={handleReferenceInputActivity("applyRange")}
            onMouseUp={handleReferenceInputActivity("applyRange")}
            onChange={handleReferenceInputChange("applyRange", setRangeText)}
            aria-label={t("conditionalFormat.applyToRange")}
            aria-invalid={rangeInvalid}
            aria-describedby={rangeInvalid ? "conditional-format-range-error" : undefined}
          />
          {rangeInvalid ? (
            <span
              id="conditional-format-range-error"
              className="mt-1 block text-[12px] text-red-600"
            >
              {t("conditionalFormat.invalidRange")}
            </span>
          ) : null}
        </label>
        <div className="block">
          <span className="mb-1 block text-[13px] font-medium text-gray-700">
            {t("conditionalFormat.rule")}
          </span>
          <div
            data-testid="conditional-format-rule-chooser"
            className="space-y-2 rounded-md border border-gray-200 bg-white p-2"
          >
            <ConditionalDropdown
              value={activeRuleFamilyId}
              options={ruleFamilyOptions}
              ariaLabel={t("conditionalFormat.ruleFamily")}
              onChange={(nextValue) => selectRuleFamily(nextValue)}
              buttonTestId="conditional-format-rule-family-select"
              menuTestId="conditional-format-rule-family-menu"
            />
            <ConditionalDropdown
              value={operator}
              options={ruleOptionChoices}
              ariaLabel={t("conditionalFormat.operator")}
              onChange={(nextValue) => selectRuleOperator(nextValue)}
              buttonTestId="conditional-format-rule-option-select"
              menuTestId="conditional-format-rule-option-menu"
            />
            {needsNumericValue ? (
              <div className={needsSecondThreshold ? "grid grid-cols-2 gap-2" : ""}>
                <div className="min-w-0">
                  <input
                    type="text"
                    inputMode="decimal"
                    ref={registerReferenceInput("threshold")}
                    className={getReferenceInputClass(
                      "threshold",
                      "h-[32px] w-full min-w-0 rounded-md border px-2 text-[13px] text-gray-800",
                      { invalid: thresholdErrorVisible },
                    )}
                    value={threshold}
                    onFocus={(event) => focusReferenceTarget("threshold", event)}
                    onSelect={handleReferenceInputActivity("threshold")}
                    onKeyUp={handleReferenceInputActivity("threshold")}
                    onMouseUp={handleReferenceInputActivity("threshold")}
                    onChange={handleReferenceInputChange("threshold", setThreshold)}
                    aria-label={t("conditionalFormat.threshold")}
                    aria-invalid={thresholdErrorVisible}
                    aria-describedby={thresholdErrorVisible ? "conditional-format-threshold-error" : undefined}
                  />
                  {renderValidationError(
                    "conditional-format-threshold-error",
                    t("conditionalFormat.invalidNumberOperand"),
                    thresholdErrorVisible,
                  )}
                </div>
                {needsSecondThreshold ? (
                  <div className="min-w-0">
                    <input
                      type="text"
                      inputMode="decimal"
                      ref={registerReferenceInput("threshold2")}
                      className={getReferenceInputClass(
                        "threshold2",
                        "h-[32px] w-full min-w-0 rounded-md border px-2 text-[13px] text-gray-800",
                        { invalid: threshold2ErrorVisible },
                      )}
                      value={threshold2}
                      onFocus={(event) => focusReferenceTarget("threshold2", event)}
                      onSelect={handleReferenceInputActivity("threshold2")}
                      onKeyUp={handleReferenceInputActivity("threshold2")}
                      onMouseUp={handleReferenceInputActivity("threshold2")}
                      onChange={handleReferenceInputChange("threshold2", setThreshold2)}
                      aria-label={t("conditionalFormat.threshold2")}
                      aria-invalid={threshold2ErrorVisible}
                      aria-describedby={threshold2ErrorVisible ? "conditional-format-threshold2-error" : undefined}
                    />
                    {renderValidationError(
                      "conditional-format-threshold2-error",
                      t("conditionalFormat.invalidNumberOperand"),
                      threshold2ErrorVisible,
                    )}
                  </div>
                ) : null}
              </div>
            ) : null}
            {needsTextValue ? (
              <div>
                <input
                  type="text"
                  ref={registerReferenceInput("textValue")}
                  className={getReferenceInputClass(
                    "textValue",
                    "h-[32px] w-full min-w-0 rounded-md border px-2 text-[13px] text-gray-800",
                    { invalid: textValueErrorVisible },
                  )}
                  value={textValue}
                  onFocus={(event) => focusReferenceTarget("textValue", event)}
                  onSelect={handleReferenceInputActivity("textValue")}
                  onKeyUp={handleReferenceInputActivity("textValue")}
                  onMouseUp={handleReferenceInputActivity("textValue")}
                  onChange={handleReferenceInputChange("textValue", setTextValue)}
                  aria-label={t("conditionalFormat.textValue")}
                  aria-invalid={textValueErrorVisible}
                  aria-describedby={textValueErrorVisible ? "conditional-format-text-error" : undefined}
                />
                {renderValidationError(
                  "conditional-format-text-error",
                  t("conditionalFormat.invalidTextOperand"),
                  textValueErrorVisible,
                )}
              </div>
            ) : null}
            {needsDateValue ? (
              <div>
                <input
                  type="text"
                  ref={registerReferenceInput("dateValue")}
                  className={getReferenceInputClass(
                    "dateValue",
                    "h-[32px] w-full min-w-0 rounded-md border px-2 text-[13px] text-gray-800",
                    { invalid: dateValueErrorVisible },
                  )}
                  value={dateValue}
                  onFocus={(event) => focusReferenceTarget("dateValue", event)}
                  onSelect={handleReferenceInputActivity("dateValue")}
                  onKeyUp={handleReferenceInputActivity("dateValue")}
                  onMouseUp={handleReferenceInputActivity("dateValue")}
                  onChange={handleReferenceInputChange("dateValue", setDateValue)}
                  aria-label={t("conditionalFormat.dateValue")}
                  aria-invalid={dateValueErrorVisible}
                  aria-describedby={dateValueErrorVisible ? "conditional-format-date-error" : undefined}
                />
                {renderValidationError(
                  "conditional-format-date-error",
                  t("conditionalFormat.invalidDateOperand"),
                  dateValueErrorVisible,
                )}
              </div>
            ) : null}
            {needsFormulaValue ? (
              <div>
                <input
                  type="text"
                  ref={registerReferenceInput("formulaValue")}
                  className={getReferenceInputClass(
                    "formulaValue",
                    "h-[32px] w-full min-w-0 rounded-md border px-2 font-mono text-[13px] text-gray-800",
                    { invalid: formulaValueErrorVisible },
                  )}
                  value={formulaValue}
                  onFocus={(event) => focusReferenceTarget("formulaValue", event)}
                  onSelect={handleReferenceInputActivity("formulaValue")}
                  onKeyUp={handleReferenceInputActivity("formulaValue")}
                  onMouseUp={handleReferenceInputActivity("formulaValue")}
                  onChange={handleReferenceInputChange("formulaValue", setFormulaValue)}
                  aria-label={t("conditionalFormat.formulaValue")}
                  aria-invalid={formulaValueErrorVisible}
                  aria-describedby={formulaValueErrorVisible ? "conditional-format-formula-error" : undefined}
                />
                {renderValidationError(
                  "conditional-format-formula-error",
                  t("conditionalFormat.invalidFormula"),
                  formulaValueErrorVisible,
                )}
              </div>
            ) : null}
            {needsRankedValue ? (
              <div className="grid grid-cols-2 gap-2">
                <label className="block">
                  <span className="mb-1 block text-[13px] font-medium text-gray-700">
                    {t("conditionalFormat.rankedValue")}
                  </span>
                  <input
                    type="number"
                    min={rankedMode === "count" ? 1 : 0.01}
                    max={rankedMode === "percent" ? 100 : undefined}
                    step={rankedMode === "count" ? 1 : 0.01}
                    className="h-[32px] w-full min-w-0 rounded-md border border-gray-300 px-2 text-[13px] text-gray-800"
                    value={rankedValue}
                    onFocus={clearReferenceTarget}
                    onChange={(event) => setRankedValue(event.target.value)}
                    aria-label={t("conditionalFormat.rankedValue")}
                  />
                </label>
                <div>
                  <span className="mb-1 block text-[13px] font-medium text-gray-700">
                    {t("conditionalFormat.rankMode")}
                  </span>
                  <div
                    className="grid h-[32px] grid-cols-2 rounded-md border border-gray-300 bg-gray-50 p-0.5"
                    role="group"
                    aria-label={t("conditionalFormat.rankMode")}
                  >
                    {(["count", "percent"] as const).map((mode) => (
                      <button
                        key={mode}
                        type="button"
                        className={`rounded px-2 text-[12px] font-medium ${
                          rankedMode === mode
                            ? "bg-white text-blue-700 shadow-sm"
                            : "text-gray-600 hover:bg-white/70"
                        }`}
                        onClick={() => {
                          clearReferenceTarget();
                          setRankedMode(mode);
                        }}
                        aria-pressed={rankedMode === mode}
                      >
                        {mode === "count"
                          ? t("conditionalFormat.rankModeItems")
                          : t("conditionalFormat.rankModePercent")}
                      </button>
                    ))}
                  </div>
                </div>
              </div>
            ) : null}
          </div>
        </div>
      </div>
      <div className="space-y-3 rounded-md border border-blue-100 bg-blue-50/45 px-3 py-3 shadow-[inset_3px_0_0_rgba(59,130,246,0.28)]">
        {needsColorScale ? (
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
              {renderColorScaleStopControl(
                "min",
                t("conditionalFormat.minValue"),
                t("conditionalFormat.minValueType"),
                minStopType,
                minStopValue,
                minStopInvalid,
                MIN_COLOR_SCALE_STOP_OPTIONS,
                setMinStopValue,
              )}
              {colorScaleStops === "3"
                ? renderColorScaleStopControl(
                    "mid",
                    t("conditionalFormat.midValue"),
                    t("conditionalFormat.midValueType"),
                    midStopType,
                    midStopValue,
                    midStopInvalid,
                    MID_COLOR_SCALE_STOP_OPTIONS,
                    setMidStopValue,
                  )
                : null}
              {renderColorScaleStopControl(
                "max",
                t("conditionalFormat.maxValue"),
                t("conditionalFormat.maxValueType"),
                maxStopType,
                maxStopValue,
                maxStopInvalid,
                MAX_COLOR_SCALE_STOP_OPTIONS,
                setMaxStopValue,
              )}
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
        ) : needsDataBar ? (
          <>
            <div className="grid grid-cols-2 gap-3">
              {renderColorScaleStopControl(
                "min",
                t("conditionalFormat.minValue"),
                t("conditionalFormat.minValueType"),
                minStopType,
                minStopValue,
                minStopInvalid,
                MIN_COLOR_SCALE_STOP_OPTIONS,
                setMinStopValue,
              )}
              {renderColorScaleStopControl(
                "max",
                t("conditionalFormat.maxValue"),
                t("conditionalFormat.maxValueType"),
                maxStopType,
                maxStopValue,
                maxStopInvalid,
                MAX_COLOR_SCALE_STOP_OPTIONS,
                setMaxStopValue,
              )}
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
        ) : (
          <>
            <div
              className="space-y-2"
              role="toolbar"
              aria-label={t("conditionalFormat.formatToolbar")}
              onFocus={clearReferenceTarget}
            >
              <div className="flex min-w-0 items-center gap-1">
                <ConditionalDisplayFormatPicker
                  value={displayFormat}
                  currencySymbol={currencySymbol}
                  locale={locale}
                  functionLanguage={functionLanguage}
                  dateOrderPreference={dateOrderPreference}
                  decimalSeparator={decimalSeparator}
                  thousandsSeparator={thousandsSeparator}
                  onChange={setDisplayFormat}
                />
                <ConditionalFontFamilyPicker
                  value={fontFamily}
                  onChange={setFontFamily}
                />
                <ConditionalFontSizeControls
                  value={fontSize}
                  onChange={setFontSize}
                />
              </div>
              <div className="flex min-w-0 items-center gap-1">
                <FormatToolbarButton
                  title={t("conditionalFormat.bold")}
                  active={styleBold}
                  onClick={() => setStyleBold((value) => !value)}
                >
                  <BoldIcon />
                </FormatToolbarButton>
                <FormatToolbarButton
                  title={t("conditionalFormat.italic")}
                  active={styleItalic}
                  onClick={() => setStyleItalic((value) => !value)}
                >
                  <ItalicIcon />
                </FormatToolbarButton>
                <FormatToolbarButton
                  title={t("conditionalFormat.underline")}
                  active={styleUnderline}
                  onClick={() => setStyleUnderline((value) => !value)}
                >
                  <UnderlineIcon />
                </FormatToolbarButton>
                <FormatToolbarButton
                  title={t("conditionalFormat.strikethrough")}
                  active={styleStrikethrough}
                  onClick={() => setStyleStrikethrough((value) => !value)}
                >
                  <StrikethroughIcon />
                </FormatToolbarButton>
                <div className="mx-1 h-6 w-px bg-gray-200" aria-hidden="true" />
                <div onFocus={clearReferenceTarget}>
                  <ColorPickerButton
                    title={t("conditionalFormat.fillColor")}
                    menuLabel={t("toolbar.backgroundColorOptions")}
                    getSwatchAriaLabel={(color) => t("toolbar.useBackgroundColor", { color })}
                    moreColorsInputLabel={t("toolbar.backgroundColorMoreColors")}
                    moreColorsLabel={t("toolbar.moreColors")}
                    customColorsLabel={t("toolbar.customColors")}
                    resetLabel={t("toolbar.reset")}
                    moreColorsInputTestId="conditional-format-fill-color-more-input"
                    color={fillColor}
                    defaultColor={DEFAULT_FILL_COLOR}
                    customColors={customColors}
                    icon={<FillColorIcon color={fillColor} />}
                    placement="top"
                    onChange={setFillColor}
                    onRememberCustomColor={onRememberCustomColor}
                  />
                </div>
                <div onFocus={clearReferenceTarget}>
                  <ColorPickerButton
                    title={t("conditionalFormat.textColor")}
                    menuLabel={t("toolbar.textColorOptions")}
                    getSwatchAriaLabel={(color) => t("toolbar.useTextColor", { color })}
                    moreColorsInputLabel={t("toolbar.textColorMoreColors")}
                    moreColorsLabel={t("toolbar.moreColors")}
                    customColorsLabel={t("toolbar.customColors")}
                    resetLabel={t("toolbar.reset")}
                    moreColorsInputTestId="conditional-format-text-color-more-input"
                    color={textColor}
                    defaultColor={DEFAULT_TEXT_COLOR}
                    customColors={customColors}
                    icon={<TextColorIcon color={textColor} />}
                    placement="top"
                    onChange={setTextColor}
                    onRememberCustomColor={onRememberCustomColor}
                  />
                </div>
              </div>
              <div className="flex min-w-0 items-center gap-1">
                <FormatToolbarButton
                  title={t("toolbar.alignLeft")}
                  active={horizontalAlign === "left"}
                  onClick={() => toggleHorizontalAlign("left")}
                >
                  <AlignIcon type="left" />
                </FormatToolbarButton>
                <FormatToolbarButton
                  title={t("toolbar.alignCenter")}
                  active={horizontalAlign === "center"}
                  onClick={() => toggleHorizontalAlign("center")}
                >
                  <AlignIcon type="center" />
                </FormatToolbarButton>
                <FormatToolbarButton
                  title={t("toolbar.alignRight")}
                  active={horizontalAlign === "right"}
                  onClick={() => toggleHorizontalAlign("right")}
                >
                  <AlignIcon type="right" />
                </FormatToolbarButton>
                <div className="mx-1 h-6 w-px bg-gray-200" aria-hidden="true" />
                <FormatToolbarButton
                  title={t("toolbar.alignTop")}
                  active={verticalAlign === "top"}
                  onClick={() => toggleVerticalAlign("top")}
                >
                  <VerticalAlignIcon type="top" />
                </FormatToolbarButton>
                <FormatToolbarButton
                  title={t("toolbar.alignMiddle")}
                  active={verticalAlign === "middle"}
                  onClick={() => toggleVerticalAlign("middle")}
                >
                  <VerticalAlignIcon type="middle" />
                </FormatToolbarButton>
                <FormatToolbarButton
                  title={t("toolbar.alignBottom")}
                  active={verticalAlign === "bottom"}
                  onClick={() => toggleVerticalAlign("bottom")}
                >
                  <VerticalAlignIcon type="bottom" />
                </FormatToolbarButton>
                <div className="mx-1 h-6 w-px bg-gray-200" aria-hidden="true" />
                <ConditionalWrapPicker
                  value={wrapStyle}
                  onChange={setWrapStyle}
                />
              </div>
            </div>
            <div
              className="flex min-h-[42px] rounded-md border border-gray-200 px-3 py-2 text-[13px] font-medium"
              style={{
                alignItems: verticalAlign === "top"
                  ? "flex-start"
                  : verticalAlign === "bottom"
                    ? "flex-end"
                    : "center",
                backgroundColor: fillColor ?? "#ffffff",
                color: textColor ?? previewDisplay.color ?? "#111827",
                fontFamily: fontFamily ?? undefined,
                fontSize: fontSize ? `${fontSize}px` : undefined,
                fontWeight: styleBold ? 700 : 500,
                fontStyle: styleItalic ? "italic" : undefined,
                justifyContent: horizontalAlign === "center"
                  ? "center"
                  : horizontalAlign === "right"
                    ? "flex-end"
                    : "flex-start",
                textAlign: horizontalAlign ?? "left",
                textDecorationLine: [
                  styleUnderline ? "underline" : "",
                  styleStrikethrough ? "line-through" : "",
                ].filter(Boolean).join(" ") || undefined,
                overflow: wrapStyle === "clip" ? "hidden" : undefined,
                textOverflow: wrapStyle === "clip" ? "clip" : undefined,
                whiteSpace: wrapStyle === "wrap" ? "normal" : "nowrap",
              }}
            >
              {previewDisplay.text}
            </div>
            {renderValidationError(
              "conditional-format-style-error",
              t("conditionalFormat.styleRequired"),
              regularStyleOutputInvalid,
            )}
          </>
        )}
      </div>
      <label className="flex items-center gap-2 text-[13px] font-medium text-gray-700">
        <input
          type="checkbox"
          className="h-4 w-4 rounded border-gray-300 text-blue-600"
          checked={stopIfTrue}
          onFocus={clearReferenceTarget}
          onChange={(event) => setStopIfTrue(event.target.checked)}
          aria-label={t("conditionalFormat.stopIfTrue")}
        />
        <span>{t("conditionalFormat.stopIfTrue")}</span>
      </label>
    </div>
  );
}
