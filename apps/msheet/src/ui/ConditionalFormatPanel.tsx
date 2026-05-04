import {
  useEffect,
  useMemo,
  useRef,
  useState,
} from "react";
import {
  type CellFormat,
  type ConditionalFormatRule,
  type SelectionRange,
} from "./spreadsheet-ui-session";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import {
  conditionalFormatRulesIntersectRanges,
  formatConditionalFormatRanges,
  getConditionalFormatFormulaArgumentSeparator,
} from "../store/conditional-format-helpers";
import { useUiStrings } from "./ui-i18n";
import {
  EMPTY_RULES,
  type ColorScaleStopType,
  type ConditionalFormatConditionOption,
  type RulePickerGroupId,
} from "./conditional-format-panel-model";
import { ConditionalFormatRuleFormFields } from "./conditional-format-rule-form-fields";
import {
  ConditionalFormatRulesList,
  type ConditionalFormatRuleScope,
} from "./conditional-format-rules-list";
import { useConditionalFormatPanelStoreBridge } from "./use-conditional-format-panel-store-bridge";
import { useConditionalFormatReferenceEditing } from "./use-conditional-format-reference-editing";
import { useConditionalFormatRuleForm } from "./use-conditional-format-rule-form";
import { useConditionalFormatRuleOptions } from "./use-conditional-format-rule-options";

interface ConditionalFormatPanelProps {
  onClose: () => void;
}

export function ConditionalFormatPanel({ onClose }: ConditionalFormatPanelProps) {
  const { t } = useUiStrings();
  const locale = useSpreadsheetStore((s) => s.locale);
  const functionLanguage = useSpreadsheetStore((s) => s.functionLanguage);
  const dateOrderPreference = useSpreadsheetStore((s) => s.dateOrderPreference);
  const decimalSeparator = useSpreadsheetStore((s) => s.decimalSeparator);
  const thousandsSeparator = useSpreadsheetStore((s) => s.thousandsSeparator);
  const currencySymbol = useSpreadsheetStore((s) => s.currencySymbol);
  const allRules = useSpreadsheetStore(
    (s) => s.sheets[s.activeSheetId]?.conditionalFormats ?? EMPTY_RULES,
  );
  const addConditionalFormatRule = useSpreadsheetStore((s) => s.addConditionalFormatRule);
  const updateConditionalFormatRule = useSpreadsheetStore((s) => s.updateConditionalFormatRule);
  const duplicateConditionalFormatRule = useSpreadsheetStore((s) => s.duplicateConditionalFormatRule);
  const deleteConditionalFormatRule = useSpreadsheetStore((s) => s.deleteConditionalFormatRule);
  const clearSelectedConditionalFormatRules = useSpreadsheetStore((s) => s.clearSelectedConditionalFormatRules);
  const clearAllConditionalFormatRules = useSpreadsheetStore((s) => s.clearAllConditionalFormatRules);
  const moveConditionalFormatRule = useSpreadsheetStore((s) => s.moveConditionalFormatRule);
  const setConditionalFormatInputRefs = useSpreadsheetStore((s) => s.setConditionalFormatInputRefs);
  const customColorsKey = useSpreadsheetStore((s) => s.customColors.join("\0"));
  const rememberCustomColor = useSpreadsheetStore((s) => s.rememberCustomColor);
  const conditionalFormatStore = useConditionalFormatPanelStoreBridge();
  const getCurrentSelectionRanges = conditionalFormatStore.getCurrentSelectionRanges;
  const rangeSeparator = getConditionalFormatFormulaArgumentSeparator();
  const getCurrentSelectionRangeText = () => (
    formatConditionalFormatRanges(getCurrentSelectionRanges(), rangeSeparator)
  );
  const {
    beginEdit: beginEditForm,
    buildRuleDraft,
    canApply,
    colorScaleStops,
    dataBarAxisColor,
    dataBarColor,
    dataBarNegativeColor,
    dataBarShowValue,
    dateValue,
    dateValueErrorVisible,
    displayFormat,
    editingRuleId,
    fillColor,
    fontFamily,
    fontSize,
    formulaValue,
    formulaValueErrorVisible,
    formMode,
    getReferenceTargetValue,
    horizontalAlign,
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
    parsedRanges,
    rangeInvalid,
    rangeText,
    rankedMode,
    rankedValue,
    referenceValues,
    regularStyleOutputInvalid,
    resetFormFields: resetFormFieldState,
    selectColorScaleStopType: selectColorScaleStopTypeState,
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
    setFormMode,
    setMaxColor,
    setMaxStopValue,
    setMidColor,
    setMidStopValue,
    setMinColor,
    setMinStopValue,
    setOperator,
    setRangeText,
    setRankedMode,
    setRankedValue,
    setReferenceTargetValue,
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
    stopIfTrue,
    styleBold,
    styleItalic,
    styleStrikethrough,
    styleUnderline,
    textColor,
    textValue,
    textValueErrorVisible,
    threshold,
    threshold2,
    threshold2ErrorVisible,
    thresholdErrorVisible,
    toggleHorizontalAlign: toggleHorizontalAlignState,
    toggleVerticalAlign: toggleVerticalAlignState,
    verticalAlign,
    wrapStyle,
  } = useConditionalFormatRuleForm({
    allRules,
    getCurrentSelectionRangeText,
    rangeSeparator,
  });
  const {
    getRuleSummary,
    resolveRuleFamilyOperator,
    ruleFamilyOptions,
    ruleOptionChoices,
    selectedRulePickerGroup,
  } = useConditionalFormatRuleOptions({
    dateOrderPreference,
    locale,
    operator,
  });
  const [ruleScope, setRuleScope] = useState<ConditionalFormatRuleScope>("worksheet");
  const [ruleScopeSelectionRanges, setRuleScopeSelectionRanges] = useState<SelectionRange[]>(getCurrentSelectionRanges);
  const [rulesMenuOpen, setRulesMenuOpen] = useState(false);
  const [rulesMenuAvailability, setRulesMenuAvailability] = useState({
    clearSelected: false,
    clearAll: false,
  });
  const rulesMenuRef = useRef<HTMLDivElement | null>(null);
  const customColors = useMemo(
    () => (customColorsKey === "" ? [] : customColorsKey.split("\0")),
    [customColorsKey],
  );
  const visibleRules = useMemo(
    () => (ruleScope === "worksheet"
      ? allRules
      : allRules.filter((rule) => conditionalFormatRulesIntersectRanges([rule], ruleScopeSelectionRanges))),
    [allRules, ruleScope, ruleScopeSelectionRanges],
  );
  const {
    clearReferenceTarget,
    focusReferenceTarget,
    handleReferenceInputActivity,
    handleReferenceInputChange,
    referenceInputClass,
    registerReferenceInput,
  } = useConditionalFormatReferenceEditing({
    conditionalFormatStore,
    formMode,
    getCurrentSelectionRanges,
    getReferenceTargetValue,
    parsedRanges,
    rangeSeparator,
    referenceValues,
    setConditionalFormatInputRefs,
    setRangeText,
    setReferenceTargetValue,
  });
  const formTitle = formMode === "edit"
    ? t("conditionalFormat.editRule")
    : t("conditionalFormat.newRule");

  useEffect(() => {
    if (ruleScope !== "selection") return undefined;

    setRuleScopeSelectionRanges(getCurrentSelectionRanges());
    return conditionalFormatStore.subscribeSelectionRanges((nextRanges) => {
      setRuleScopeSelectionRanges(nextRanges);
    });
  }, [ruleScope]);

  useEffect(() => {
    if (!rulesMenuOpen) return undefined;

    const handlePointerDown = (event: MouseEvent) => {
      const target = event.target;
      if (target instanceof Node && rulesMenuRef.current?.contains(target)) return;
      setRulesMenuOpen(false);
    };
    const handleKeyDown = (event: KeyboardEvent) => {
      if (event.key === "Escape") setRulesMenuOpen(false);
    };

    document.addEventListener("mousedown", handlePointerDown);
    document.addEventListener("keydown", handleKeyDown);
    return () => {
      document.removeEventListener("mousedown", handlePointerDown);
      document.removeEventListener("keydown", handleKeyDown);
    };
  }, [rulesMenuOpen]);

  const resetFormFields = () => {
    resetFormFieldState();
    clearReferenceTarget();
    setRulesMenuOpen(false);
  };

  const openNewForm = () => {
    resetFormFields();
    setFormMode("new");
  };

  const closeForm = () => {
    setFormMode(null);
    resetFormFields();
  };

  const refreshRulesMenuAvailability = () => {
    const { currentRules, selectionRanges } = conditionalFormatStore.getRulesMenuSnapshot();
    setRulesMenuAvailability({
      clearSelected: conditionalFormatRulesIntersectRanges(currentRules, selectionRanges),
      clearAll: currentRules.length > 0,
    });
  };

  const toggleRulesMenu = () => {
    if (rulesMenuOpen) {
      setRulesMenuOpen(false);
      return;
    }

    refreshRulesMenuAvailability();
    setRulesMenuOpen(true);
  };

  const handleClearSelectedRules = () => {
    if (!rulesMenuAvailability.clearSelected) return;
    clearSelectedConditionalFormatRules();
    setRulesMenuOpen(false);
  };

  const handleClearAllRules = () => {
    if (!rulesMenuAvailability.clearAll) return;
    setRulesMenuOpen(false);
    if (!window.confirm(t("conditionalFormat.clearAllRulesConfirm"))) return;
    const cleared = clearAllConditionalFormatRules();
    if (cleared) closeForm();
  };

  const handleRuleScopeChange = (nextScope: ConditionalFormatRuleScope) => {
    if (nextScope === "selection") {
      setRuleScopeSelectionRanges(getCurrentSelectionRanges());
    }
    setRuleScope(nextScope);
    setRulesMenuOpen(false);
  };

  const selectRuleOperator = (nextOperator: ConditionalFormatConditionOption) => {
    clearReferenceTarget();
    setOperator(nextOperator);
  };

  const selectRuleFamily = (groupId: RulePickerGroupId) => {
    const nextOperator = resolveRuleFamilyOperator(groupId);
    if (!nextOperator) return;
    if (nextOperator === operator) {
      clearReferenceTarget();
      return;
    }
    selectRuleOperator(nextOperator);
  };

  const toggleHorizontalAlign = (nextAlign: NonNullable<CellFormat["align"]>) => {
    clearReferenceTarget();
    toggleHorizontalAlignState(nextAlign);
  };

  const toggleVerticalAlign = (nextAlign: NonNullable<CellFormat["verticalAlign"]>) => {
    clearReferenceTarget();
    toggleVerticalAlignState(nextAlign);
  };

  const selectColorScaleStopType = (
    target: "min" | "mid" | "max",
    stopType: ColorScaleStopType,
  ) => {
    clearReferenceTarget();
    selectColorScaleStopTypeState(target, stopType);
  };

  const beginEdit = (rule: ConditionalFormatRule) => {
    clearReferenceTarget();
    beginEditForm(rule);
  };

  const submitRule = () => {
    const draft = buildRuleDraft();
    if (!draft) return;

    if (formMode === "edit" && editingRuleId) {
      const updated = updateConditionalFormatRule(
        editingRuleId,
        draft.condition,
        draft.format,
        draft.ranges,
        draft.stopIfTrue,
      );
      if (updated) {
        closeForm();
      }
      return;
    }

    const added = addConditionalFormatRule(
      draft.condition,
      draft.format,
      draft.ranges,
      draft.stopIfTrue,
    );
    if (added) {
      closeForm();
    }
  };

  return (
    <aside
      role="complementary"
      aria-label={t("conditionalFormat.title")}
      className="flex w-[340px] shrink-0 flex-col border-l border-gray-300 bg-white"
    >
      <div className="flex h-[45px] items-center justify-between border-b border-gray-200 px-4">
        <h2 className="text-[15px] font-semibold text-gray-900">
          {t("conditionalFormat.title")}
        </h2>
        <button
          type="button"
          className="rounded-md px-2 py-1 text-[13px] text-gray-500 hover:bg-gray-100"
          onClick={onClose}
          aria-label={t("conditionalFormat.close")}
        >
          {t("conditionalFormat.close")}
        </button>
      </div>
      <div className="flex flex-1 flex-col overflow-y-auto">
        <ConditionalFormatRulesList
          allRules={allRules}
          visibleRules={visibleRules}
          selectedRuleId={formMode === "edit" ? editingRuleId : null}
          ruleScope={ruleScope}
          rangeSeparator={rangeSeparator}
          rulesMenuOpen={rulesMenuOpen}
          rulesMenuAvailability={rulesMenuAvailability}
          rulesMenuRef={rulesMenuRef}
          getRuleSummary={getRuleSummary}
          onNewRule={openNewForm}
          onToggleRulesMenu={toggleRulesMenu}
          onClearSelectedRules={handleClearSelectedRules}
          onClearAllRules={handleClearAllRules}
          onRuleScopeChange={handleRuleScopeChange}
          onEditRule={beginEdit}
          onMoveRule={moveConditionalFormatRule}
          onDuplicateRule={duplicateConditionalFormatRule}
          onDeleteRule={deleteConditionalFormatRule}
        />
        {formMode ? (
          <form
            className="mt-auto border-t border-gray-200 px-4 py-4"
            onSubmit={(event) => {
              event.preventDefault();
              submitRule();
            }}
          >
          <div className="mb-3 flex items-center justify-between">
            <h3 className="text-[13px] font-semibold text-gray-800">
              {formTitle}
            </h3>
            {formMode === "edit" ? (
              <button
                type="button"
                className="rounded-md px-2 py-1 text-[12px] text-gray-600 hover:bg-gray-100"
                onClick={closeForm}
              >
                {t("conditionalFormat.cancelEdit")}
              </button>
            ) : null}
          </div>
          <ConditionalFormatRuleFormFields
            activeRuleFamilyId={selectedRulePickerGroup.id}
            colorScaleStops={colorScaleStops}
            currencySymbol={currencySymbol}
            customColors={customColors}
            dataBarAxisColor={dataBarAxisColor}
            dataBarColor={dataBarColor}
            dataBarNegativeColor={dataBarNegativeColor}
            dataBarShowValue={dataBarShowValue}
            dateOrderPreference={dateOrderPreference}
            dateValue={dateValue}
            dateValueErrorVisible={dateValueErrorVisible}
            decimalSeparator={decimalSeparator}
            displayFormat={displayFormat}
            fillColor={fillColor}
            fontFamily={fontFamily}
            fontSize={fontSize}
            formulaValue={formulaValue}
            formulaValueErrorVisible={formulaValueErrorVisible}
            functionLanguage={functionLanguage}
            horizontalAlign={horizontalAlign}
            locale={locale}
            maxColor={maxColor}
            maxStopInvalid={maxStopInvalid}
            maxStopType={maxStopType}
            maxStopValue={maxStopValue}
            midColor={midColor}
            midStopInvalid={midStopInvalid}
            midStopType={midStopType}
            midStopValue={midStopValue}
            minColor={minColor}
            minStopInvalid={minStopInvalid}
            minStopType={minStopType}
            minStopValue={minStopValue}
            needsColorScale={needsColorScale}
            needsDataBar={needsDataBar}
            needsDateValue={needsDateValue}
            needsFormulaValue={needsFormulaValue}
            needsNumericValue={needsNumericValue}
            needsRankedValue={needsRankedValue}
            needsSecondThreshold={needsSecondThreshold}
            needsTextValue={needsTextValue}
            operator={operator}
            rangeInvalid={rangeInvalid}
            rangeText={rangeText}
            rankedMode={rankedMode}
            rankedValue={rankedValue}
            regularStyleOutputInvalid={regularStyleOutputInvalid}
            ruleFamilyOptions={ruleFamilyOptions}
            ruleOptionChoices={ruleOptionChoices}
            stopIfTrue={stopIfTrue}
            styleBold={styleBold}
            styleItalic={styleItalic}
            styleStrikethrough={styleStrikethrough}
            styleUnderline={styleUnderline}
            textColor={textColor}
            textValue={textValue}
            textValueErrorVisible={textValueErrorVisible}
            thousandsSeparator={thousandsSeparator}
            threshold={threshold}
            threshold2={threshold2}
            threshold2ErrorVisible={threshold2ErrorVisible}
            thresholdErrorVisible={thresholdErrorVisible}
            verticalAlign={verticalAlign}
            wrapStyle={wrapStyle}
            clearReferenceTarget={clearReferenceTarget}
            focusReferenceTarget={focusReferenceTarget}
            getReferenceInputClass={referenceInputClass}
            handleReferenceInputActivity={handleReferenceInputActivity}
            handleReferenceInputChange={handleReferenceInputChange}
            onRememberCustomColor={rememberCustomColor}
            registerReferenceInput={registerReferenceInput}
            selectColorScaleStopType={selectColorScaleStopType}
            selectRuleFamily={selectRuleFamily}
            selectRuleOperator={selectRuleOperator}
            setColorScaleStops={setColorScaleStops}
            setDataBarAxisColor={setDataBarAxisColor}
            setDataBarColor={setDataBarColor}
            setDataBarNegativeColor={setDataBarNegativeColor}
            setDataBarShowValue={setDataBarShowValue}
            setDateValue={setDateValue}
            setDisplayFormat={setDisplayFormat}
            setFillColor={setFillColor}
            setFontFamily={setFontFamily}
            setFontSize={setFontSize}
            setFormulaValue={setFormulaValue}
            setMaxColor={setMaxColor}
            setMaxStopValue={setMaxStopValue}
            setMidColor={setMidColor}
            setMidStopValue={setMidStopValue}
            setMinColor={setMinColor}
            setMinStopValue={setMinStopValue}
            setRankedMode={setRankedMode}
            setRankedValue={setRankedValue}
            setRangeText={setRangeText}
            setStopIfTrue={setStopIfTrue}
            setStyleBold={setStyleBold}
            setStyleItalic={setStyleItalic}
            setStyleStrikethrough={setStyleStrikethrough}
            setStyleUnderline={setStyleUnderline}
            setTextColor={setTextColor}
            setTextValue={setTextValue}
            setThreshold={setThreshold}
            setThreshold2={setThreshold2}
            setWrapStyle={setWrapStyle}
            toggleHorizontalAlign={toggleHorizontalAlign}
            toggleVerticalAlign={toggleVerticalAlign}
          />
          <div className="flex justify-end gap-2 pt-5">
            <button
              type="button"
              className="rounded-md px-3 py-1.5 text-[13px] text-gray-600 hover:bg-gray-100"
              onClick={closeForm}
            >
              {t("conditionalFormat.cancel")}
            </button>
            <button
              type="submit"
              className="rounded-md bg-blue-600 px-3 py-1.5 text-[13px] font-medium text-white hover:bg-blue-700 disabled:cursor-not-allowed disabled:bg-blue-300"
              disabled={!canApply}
            >
              {formMode === "edit" ? t("conditionalFormat.saveRule") : t("conditionalFormat.addRule")}
            </button>
          </div>
          </form>
        ) : null}
      </div>
    </aside>
  );
}
