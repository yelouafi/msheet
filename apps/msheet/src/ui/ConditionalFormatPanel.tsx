import {
  useEffect,
  useMemo,
  useRef,
  useState,
  type FocusEvent,
} from "react";
import {
  formatTemporalInput,
  type CellCoord,
  type CellFormat,
  type ConditionalFormatNumberOperand,
  type ConditionalFormatRule,
  type ConditionalFormatTextOperand,
  type FormulaReferenceEditState,
  type SelectionRange,
} from "./spreadsheet-ui-session";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import {
  conditionalFormatRulesIntersectRanges,
  formatConditionalFormatRanges,
  formatConditionalFormulaReferenceRanges,
  getConditionalFormatFormulaArgumentSeparator,
  getConditionalFormatRangeHighlightRefs,
  getConditionalFormulaHighlightRefs,
  startConditionalFormulaReferenceEdit,
} from "../store/conditional-format-helpers";
import { useUiStrings } from "./ui-i18n";
import {
  AVERAGE_OPERATOR_OPTIONS,
  BLANK_OPERATOR_OPTIONS,
  CELL_VALUE_OPERATOR_OPTIONS,
  COLOR_SCALE_OPERATOR_OPTIONS,
  DATA_BAR_OPERATOR_OPTIONS,
  DATE_OPERATOR_OPTIONS,
  DUPLICATE_OPERATOR_OPTIONS,
  EMPTY_RULES,
  ERROR_OPERATOR_OPTIONS,
  FORMULA_OPERATOR_OPTIONS,
  RANKED_OPERATOR_OPTIONS,
  TEXT_OPERATOR_OPTIONS,
  getRulePickerGroupIdForOperator,
  isFormulaOperand,
  isFormulaOperandInput,
  localizeConditionalFormulaForUi,
  type ColorScaleStopType,
  type ConditionalFormatConditionOption,
  type ConditionalFormatReferenceTarget,
  type RulePickerGroupId,
} from "./conditional-format-panel-model";
import { ConditionalFormatRuleFormFields } from "./conditional-format-rule-form-fields";
import {
  ConditionalFormatRulesList,
  type ConditionalFormatRuleScope,
} from "./conditional-format-rules-list";
import { useConditionalFormatPanelStoreBridge } from "./use-conditional-format-panel-store-bridge";
import { useConditionalFormatRuleForm } from "./use-conditional-format-rule-form";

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
  const [ruleScope, setRuleScope] = useState<ConditionalFormatRuleScope>("worksheet");
  const [ruleScopeSelectionRanges, setRuleScopeSelectionRanges] = useState<SelectionRange[]>(getCurrentSelectionRanges);
  const [rulesMenuOpen, setRulesMenuOpen] = useState(false);
  const [rulesMenuAvailability, setRulesMenuAvailability] = useState({
    clearSelected: false,
    clearAll: false,
  });
  const [activeReferenceTarget, setActiveReferenceTarget] =
    useState<ConditionalFormatReferenceTarget | null>(null);
  const inputRefs = useRef<Partial<Record<ConditionalFormatReferenceTarget, HTMLInputElement>>>({});
  const rulesMenuRef = useRef<HTMLDivElement | null>(null);
  const inputSelectionRef = useRef<Partial<Record<
    ConditionalFormatReferenceTarget,
    { start: number; end: number }
  >>>({});
  const selectionCaptureBaselineRef = useRef<SelectionRange[] | null>(null);
  const formulaReferenceEditRef = useRef<{
    target: ConditionalFormatReferenceTarget;
    state: FormulaReferenceEditState;
  } | null>(null);
  const referenceEditingSheetIdRef = useRef(conditionalFormatStore.getActiveSheetId());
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
  const formTitle = formMode === "edit"
    ? t("conditionalFormat.editRule")
    : t("conditionalFormat.newRule");

  const rememberInputSelection = (
    target: ConditionalFormatReferenceTarget,
    input: HTMLInputElement,
  ) => {
    inputSelectionRef.current[target] = {
      start: input.selectionStart ?? input.value.length,
      end: input.selectionEnd ?? input.value.length,
    };
  };

  const focusReferenceTarget = (
    target: ConditionalFormatReferenceTarget,
    event: FocusEvent<HTMLInputElement>,
  ) => {
    if (activeReferenceTarget !== target) {
      formulaReferenceEditRef.current = null;
    }
    referenceEditingSheetIdRef.current = conditionalFormatStore.getActiveSheetId();
    setActiveReferenceTarget(target);
    selectionCaptureBaselineRef.current = getCurrentSelectionRanges();
    rememberInputSelection(target, event.currentTarget);
  };

  const registerReferenceInput = (target: ConditionalFormatReferenceTarget) =>
    (node: HTMLInputElement | null) => {
      if (node) {
        inputRefs.current[target] = node;
      } else {
        delete inputRefs.current[target];
      }
    };

  const handleReferenceInputActivity = (target: ConditionalFormatReferenceTarget) =>
    (event: { currentTarget: HTMLInputElement }) => {
      rememberInputSelection(target, event.currentTarget);
    };

  const handleReferenceInputChange = (
    target: ConditionalFormatReferenceTarget,
    setter: (value: string) => void,
  ) => (event: { currentTarget: HTMLInputElement }) => {
    formulaReferenceEditRef.current = null;
    setter(event.currentTarget.value);
    rememberInputSelection(target, event.currentTarget);
  };

  const restoreReferenceInputFocus = (
    target: ConditionalFormatReferenceTarget,
    cursor: number,
  ) => {
    window.requestAnimationFrame(() => {
      const input = inputRefs.current[target];
      if (!input) return;
      input.focus();
      input.setSelectionRange(cursor, cursor);
      rememberInputSelection(target, input);
    });
  };

  const insertReferenceIntoFormulaTarget = (
    target: ConditionalFormatReferenceTarget,
    label: string,
    referenceAnchor: CellCoord,
    referenceCurrent: CellCoord,
    referenceSheetId: string,
  ) => {
    const currentValue = getReferenceTargetValue(target);
    const activeState = formulaReferenceEditRef.current?.target === target
      ? formulaReferenceEditRef.current.state
      : null;
    const storedSelection = inputSelectionRef.current[target] ?? {
      start: currentValue.length,
      end: currentValue.length,
    };
    const edit = startConditionalFormulaReferenceEdit({
      value: currentValue,
      label,
      selectionStart: storedSelection.start,
      selectionEnd: storedSelection.end,
      target: referenceAnchor,
      current: referenceCurrent,
      sheetId: referenceSheetId,
      activeState,
      replaceNonFormulaValue: target !== "formulaValue" && !isFormulaOperandInput(currentValue),
    });

    formulaReferenceEditRef.current = {
      target,
      state: edit.referenceState,
    };
    setReferenceTargetValue(target, edit.value);
    restoreReferenceInputFocus(target, edit.cursor);
  };

  const referenceInputClass = (
    target: ConditionalFormatReferenceTarget,
    baseClassName: string,
    options: { invalid?: boolean } = {},
  ) => {
    const borderClass = options.invalid
      ? "border-red-400"
      : activeReferenceTarget === target
        ? "border-blue-500 ring-2 ring-blue-100"
        : "border-gray-300";
    return `${baseClassName} ${borderClass}`;
  };

  const clearReferenceTarget = () => {
    setActiveReferenceTarget(null);
    selectionCaptureBaselineRef.current = null;
    formulaReferenceEditRef.current = null;
  };

  const activeInputRefs = useMemo(() => {
    if (!formMode || !activeReferenceTarget) return [];

    if (activeReferenceTarget === "applyRange") {
      return getConditionalFormatRangeHighlightRefs(parsedRanges);
    }

    return getConditionalFormulaHighlightRefs(getReferenceTargetValue(activeReferenceTarget));
  }, [
    activeReferenceTarget,
    formMode,
    parsedRanges,
    referenceValues,
  ]);

  useEffect(() => {
    setConditionalFormatInputRefs(activeInputRefs);
  }, [activeInputRefs, setConditionalFormatInputRefs]);

  useEffect(() => () => {
    setConditionalFormatInputRefs([]);
  }, [setConditionalFormatInputRefs]);

  useEffect(() => {
    if (ruleScope !== "selection") return undefined;

    setRuleScopeSelectionRanges(getCurrentSelectionRanges());
    return conditionalFormatStore.subscribeSelectionRanges((nextRanges) => {
      setRuleScopeSelectionRanges(nextRanges);
    });
  }, [ruleScope]);

  useEffect(() => {
    if (!formMode || !activeReferenceTarget) return undefined;

    return conditionalFormatStore.subscribeSelectionRanges((nextRanges, activeSheetId) => {
      if (selectionCaptureBaselineRef.current === nextRanges) return;

      selectionCaptureBaselineRef.current = nextRanges;
      const nextRangeText = formatConditionalFormatRanges(nextRanges, rangeSeparator);

      if (activeReferenceTarget === "applyRange") {
        setRangeText(nextRangeText);
        return;
      }

      const referenceRange = nextRanges[0];
      if (!referenceRange) return;
      const nextFormulaReferenceText = formatConditionalFormulaReferenceRanges(
        nextRanges,
        activeSheetId,
        rangeSeparator,
        referenceEditingSheetIdRef.current,
      );
      insertReferenceIntoFormulaTarget(
        activeReferenceTarget,
        nextFormulaReferenceText,
        referenceRange.start,
        referenceRange.end,
        activeSheetId,
      );
    });
  });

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
    formulaReferenceEditRef.current = null;
    clearReferenceTarget();
    setOperator(nextOperator);
  };

  const selectRuleFamily = (groupId: RulePickerGroupId) => {
    const nextGroup = rulePickerGroups.find((group) => group.id === groupId);
    if (!nextGroup) return;
    if (nextGroup.options.includes(operator)) {
      clearReferenceTarget();
      return;
    }
    selectRuleOperator(nextGroup.options[0]);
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

  const getOperatorLabel = (value: ConditionalFormatConditionOption) => {
    switch (value) {
      case "greaterThan":
        return t("conditionalFormat.greaterThan");
      case "greaterThanOrEqual":
        return t("conditionalFormat.greaterThanOrEqual");
      case "lessThan":
        return t("conditionalFormat.lessThan");
      case "lessThanOrEqual":
        return t("conditionalFormat.lessThanOrEqual");
      case "equalTo":
        return t("conditionalFormat.equalTo");
      case "notEqualTo":
        return t("conditionalFormat.notEqualTo");
      case "between":
        return t("conditionalFormat.between");
      case "notBetween":
        return t("conditionalFormat.notBetween");
      case "textContains":
        return t("conditionalFormat.textContains");
      case "textDoesNotContain":
        return t("conditionalFormat.textDoesNotContain");
      case "textBeginsWith":
        return t("conditionalFormat.textBeginsWith");
      case "textEndsWith":
        return t("conditionalFormat.textEndsWith");
      case "textEqualTo":
        return t("conditionalFormat.textEqualTo");
      case "blank":
        return t("conditionalFormat.blank");
      case "nonBlank":
        return t("conditionalFormat.nonBlank");
      case "error":
        return t("conditionalFormat.error");
      case "nonError":
        return t("conditionalFormat.nonError");
      case "duplicateValues":
        return t("conditionalFormat.duplicateValues");
      case "uniqueValues":
        return t("conditionalFormat.uniqueValues");
      case "colorScale":
        return t("conditionalFormat.colorScale");
      case "dataBar":
        return t("conditionalFormat.dataBar");
      case "topRankedValues":
        return t("conditionalFormat.topRankedValues");
      case "bottomRankedValues":
        return t("conditionalFormat.bottomRankedValues");
      case "aboveAverage":
        return t("conditionalFormat.aboveAverage");
      case "belowAverage":
        return t("conditionalFormat.belowAverage");
      case "atOrAboveAverage":
        return t("conditionalFormat.atOrAboveAverage");
      case "atOrBelowAverage":
        return t("conditionalFormat.atOrBelowAverage");
      case "customFormula":
        return t("conditionalFormat.customFormula");
      case "dateIs":
        return t("conditionalFormat.dateIs");
      case "dateBefore":
        return t("conditionalFormat.dateBefore");
      case "dateOnOrBefore":
        return t("conditionalFormat.dateOnOrBefore");
      case "dateAfter":
        return t("conditionalFormat.dateAfter");
      case "dateOnOrAfter":
        return t("conditionalFormat.dateOnOrAfter");
      case "today":
        return t("conditionalFormat.today");
      case "yesterday":
        return t("conditionalFormat.yesterday");
      case "tomorrow":
        return t("conditionalFormat.tomorrow");
      case "last7Days":
        return t("conditionalFormat.last7Days");
      case "lastWeek":
        return t("conditionalFormat.lastWeek");
      case "thisWeek":
        return t("conditionalFormat.thisWeek");
      case "nextWeek":
        return t("conditionalFormat.nextWeek");
      case "lastMonth":
        return t("conditionalFormat.lastMonth");
      case "thisMonth":
        return t("conditionalFormat.thisMonth");
      case "nextMonth":
        return t("conditionalFormat.nextMonth");
    }
  };

  const rulePickerGroups: Array<{
    id: RulePickerGroupId;
    label: string;
    options: ConditionalFormatConditionOption[];
  }> = [
    {
      id: "special",
      label: t("conditionalFormat.specialRules"),
      options: [...BLANK_OPERATOR_OPTIONS, ...ERROR_OPERATOR_OPTIONS, ...DUPLICATE_OPERATOR_OPTIONS],
    },
    {
      id: "visual",
      label: t("conditionalFormat.visualRules"),
      options: [...COLOR_SCALE_OPERATOR_OPTIONS, ...DATA_BAR_OPERATOR_OPTIONS],
    },
    {
      id: "rankedAverage",
      label: t("conditionalFormat.rankedAverageRules"),
      options: [...RANKED_OPERATOR_OPTIONS, ...AVERAGE_OPERATOR_OPTIONS],
    },
    {
      id: "number",
      label: t("conditionalFormat.numberRules"),
      options: CELL_VALUE_OPERATOR_OPTIONS,
    },
    {
      id: "text",
      label: t("conditionalFormat.textRules"),
      options: TEXT_OPERATOR_OPTIONS,
    },
    {
      id: "date",
      label: t("conditionalFormat.dateRules"),
      options: DATE_OPERATOR_OPTIONS,
    },
    {
      id: "formula",
      label: t("conditionalFormat.formulaRules"),
      options: FORMULA_OPERATOR_OPTIONS,
    },
  ];
  const selectedRulePickerGroup = rulePickerGroups.find(
    (group) => group.id === getRulePickerGroupIdForOperator(operator),
  ) ?? rulePickerGroups[0];
  const ruleFamilyOptions = rulePickerGroups.map((group) => ({
    value: group.id,
    label: group.label,
  }));
  const ruleOptionChoices = selectedRulePickerGroup.options.map((option) => ({
    value: option,
    label: getOperatorLabel(option),
  }));

  const formatNumberOperandForSummary = (operand: ConditionalFormatNumberOperand) =>
    (isFormulaOperand(operand)
      ? localizeConditionalFormulaForUi(operand.formula)
      : String(operand));

  const formatTextOperandForSummary = (operand: ConditionalFormatTextOperand) =>
    (isFormulaOperand(operand)
      ? localizeConditionalFormulaForUi(operand.formula)
      : operand);

  const formatDateOperandForSummary = (operand: ConditionalFormatNumberOperand) =>
    (isFormulaOperand(operand)
      ? localizeConditionalFormulaForUi(operand.formula)
      : formatTemporalInput(operand, "date", locale, dateOrderPreference));

  const getRuleSummary = (rule: ConditionalFormatRule) => {
    switch (rule.condition.type) {
      case "cellValue":
        switch (rule.condition.operator) {
          case "greaterThan":
            return t("conditionalFormat.ruleSummary.greaterThan", {
              value: formatNumberOperandForSummary(rule.condition.value),
            });
          case "greaterThanOrEqual":
            return t("conditionalFormat.ruleSummary.greaterThanOrEqual", {
              value: formatNumberOperandForSummary(rule.condition.value),
            });
          case "lessThan":
            return t("conditionalFormat.ruleSummary.lessThan", {
              value: formatNumberOperandForSummary(rule.condition.value),
            });
          case "lessThanOrEqual":
            return t("conditionalFormat.ruleSummary.lessThanOrEqual", {
              value: formatNumberOperandForSummary(rule.condition.value),
            });
          case "equalTo":
            return t("conditionalFormat.ruleSummary.equalTo", {
              value: formatNumberOperandForSummary(rule.condition.value),
            });
          case "notEqualTo":
            return t("conditionalFormat.ruleSummary.notEqualTo", {
              value: formatNumberOperandForSummary(rule.condition.value),
            });
          case "between":
            return t("conditionalFormat.ruleSummary.between", {
              value: formatNumberOperandForSummary(rule.condition.value),
              value2: formatNumberOperandForSummary(rule.condition.value2),
            });
          case "notBetween":
            return t("conditionalFormat.ruleSummary.notBetween", {
              value: formatNumberOperandForSummary(rule.condition.value),
              value2: formatNumberOperandForSummary(rule.condition.value2),
            });
        }
      case "text":
        switch (rule.condition.operator) {
          case "contains":
            return t("conditionalFormat.ruleSummary.textContains", {
              value: formatTextOperandForSummary(rule.condition.value),
            });
          case "notContains":
            return t("conditionalFormat.ruleSummary.textDoesNotContain", {
              value: formatTextOperandForSummary(rule.condition.value),
            });
          case "beginsWith":
            return t("conditionalFormat.ruleSummary.textBeginsWith", {
              value: formatTextOperandForSummary(rule.condition.value),
            });
          case "endsWith":
            return t("conditionalFormat.ruleSummary.textEndsWith", {
              value: formatTextOperandForSummary(rule.condition.value),
            });
          case "equalTo":
            return t("conditionalFormat.ruleSummary.textEqualTo", {
              value: formatTextOperandForSummary(rule.condition.value),
            });
        }
      case "blank":
        switch (rule.condition.operator) {
          case "blank":
            return t("conditionalFormat.ruleSummary.blank");
          case "nonBlank":
            return t("conditionalFormat.ruleSummary.nonBlank");
        }
      case "error":
        switch (rule.condition.operator) {
          case "error":
            return t("conditionalFormat.ruleSummary.error");
          case "nonError":
            return t("conditionalFormat.ruleSummary.nonError");
        }
      case "duplicateValues":
        switch (rule.condition.operator) {
          case "duplicate":
            return t("conditionalFormat.ruleSummary.duplicateValues");
          case "unique":
            return t("conditionalFormat.ruleSummary.uniqueValues");
        }
      case "colorScale":
        return t("conditionalFormat.ruleSummary.colorScale");
      case "dataBar":
        return t("conditionalFormat.ruleSummary.dataBar");
      case "rankedValues":
        if (rule.condition.direction === "top") {
          return rule.condition.mode === "count"
            ? t("conditionalFormat.ruleSummary.topRankedCount", { value: rule.condition.value })
            : t("conditionalFormat.ruleSummary.topRankedPercent", { value: rule.condition.value });
        }
        return rule.condition.mode === "count"
          ? t("conditionalFormat.ruleSummary.bottomRankedCount", { value: rule.condition.value })
          : t("conditionalFormat.ruleSummary.bottomRankedPercent", { value: rule.condition.value });
      case "averageValues":
        switch (rule.condition.operator) {
          case "aboveAverage":
            return t("conditionalFormat.ruleSummary.aboveAverage");
          case "belowAverage":
            return t("conditionalFormat.ruleSummary.belowAverage");
          case "atOrAboveAverage":
            return t("conditionalFormat.ruleSummary.atOrAboveAverage");
          case "atOrBelowAverage":
            return t("conditionalFormat.ruleSummary.atOrBelowAverage");
        }
      case "formula":
        return t("conditionalFormat.ruleSummary.customFormula", {
          formula: localizeConditionalFormulaForUi(rule.condition.formula),
        });
      case "date":
      {
        const value = "value" in rule.condition
          ? formatDateOperandForSummary(rule.condition.value)
          : "";
        switch (rule.condition.operator) {
          case "dateIs":
            return t("conditionalFormat.ruleSummary.dateIs", { value });
          case "dateBefore":
            return t("conditionalFormat.ruleSummary.dateBefore", { value });
          case "dateOnOrBefore":
            return t("conditionalFormat.ruleSummary.dateOnOrBefore", { value });
          case "dateAfter":
            return t("conditionalFormat.ruleSummary.dateAfter", { value });
          case "dateOnOrAfter":
            return t("conditionalFormat.ruleSummary.dateOnOrAfter", { value });
          case "today":
            return t("conditionalFormat.ruleSummary.today");
          case "yesterday":
            return t("conditionalFormat.ruleSummary.yesterday");
          case "tomorrow":
            return t("conditionalFormat.ruleSummary.tomorrow");
          case "last7Days":
            return t("conditionalFormat.ruleSummary.last7Days");
          case "lastWeek":
            return t("conditionalFormat.ruleSummary.lastWeek");
          case "thisWeek":
            return t("conditionalFormat.ruleSummary.thisWeek");
          case "nextWeek":
            return t("conditionalFormat.ruleSummary.nextWeek");
          case "lastMonth":
            return t("conditionalFormat.ruleSummary.lastMonth");
          case "thisMonth":
            return t("conditionalFormat.ruleSummary.thisMonth");
          case "nextMonth":
            return t("conditionalFormat.ruleSummary.nextMonth");
        }
      }
    }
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
