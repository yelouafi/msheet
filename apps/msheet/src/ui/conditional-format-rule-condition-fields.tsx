import type { FocusEvent } from "react";
import { ConditionalDropdown } from "./conditional-format-panel-controls";
import {
  type ConditionalFormatConditionOption,
  type ConditionalFormatReferenceTarget,
  type RulePickerGroupId,
} from "./conditional-format-panel-model";
import { useUiStrings } from "./ui-i18n";

type ReferenceInputTarget = ConditionalFormatReferenceTarget;

interface ConditionalFormatRuleConditionFieldsProps {
  activeRuleFamilyId: RulePickerGroupId;
  dateValue: string;
  dateValueErrorVisible: boolean;
  formulaValue: string;
  formulaValueErrorVisible: boolean;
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
  ruleFamilyOptions: Array<{ value: RulePickerGroupId; label: string }>;
  ruleOptionChoices: Array<{ value: ConditionalFormatConditionOption; label: string }>;
  textValue: string;
  textValueErrorVisible: boolean;
  threshold: string;
  threshold2: string;
  threshold2ErrorVisible: boolean;
  thresholdErrorVisible: boolean;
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
  selectRuleFamily: (groupId: RulePickerGroupId) => void;
  selectRuleOperator: (operator: ConditionalFormatConditionOption) => void;
  setDateValue: (value: string) => void;
  setFormulaValue: (value: string) => void;
  setRankedMode: (value: "count" | "percent") => void;
  setRankedValue: (value: string) => void;
  setRangeText: (value: string) => void;
  setTextValue: (value: string) => void;
  setThreshold: (value: string) => void;
  setThreshold2: (value: string) => void;
}

export function ConditionalFormatRuleConditionFields({
  activeRuleFamilyId,
  dateValue,
  dateValueErrorVisible,
  formulaValue,
  formulaValueErrorVisible,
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
  ruleFamilyOptions,
  ruleOptionChoices,
  textValue,
  textValueErrorVisible,
  threshold,
  threshold2,
  threshold2ErrorVisible,
  thresholdErrorVisible,
  clearReferenceTarget,
  focusReferenceTarget,
  getReferenceInputClass,
  handleReferenceInputActivity,
  handleReferenceInputChange,
  registerReferenceInput,
  selectRuleFamily,
  selectRuleOperator,
  setDateValue,
  setFormulaValue,
  setRankedMode,
  setRankedValue,
  setRangeText,
  setTextValue,
  setThreshold,
  setThreshold2,
}: ConditionalFormatRuleConditionFieldsProps) {
  const { t } = useUiStrings();

  const renderValidationError = (id: string, message: string, invalid: boolean) => (
    invalid ? (
      <span id={id} className="mt-1 block text-[12px] text-red-600">
        {message}
      </span>
    ) : null
  );

  return (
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
  );
}
