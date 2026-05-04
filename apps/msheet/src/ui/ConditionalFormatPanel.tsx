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
  type CellWrapStyle,
  type ConditionalFormatColorScaleStop,
  type ConditionalFormatCondition,
  type ConditionalFormatDataBarStop,
  type ConditionalFormatFormulaOperand,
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
  parseConditionalFormatRangeText,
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
  DEFAULT_COLOR_SCALE_MAX_COLOR,
  DEFAULT_COLOR_SCALE_MID_COLOR,
  DEFAULT_COLOR_SCALE_MIN_COLOR,
  DEFAULT_DATA_BAR_AXIS_COLOR,
  DEFAULT_DATA_BAR_COLOR,
  DEFAULT_DATA_BAR_NEGATIVE_COLOR,
  DEFAULT_FILL_COLOR,
  DEFAULT_TEXT_COLOR,
  DUPLICATE_OPERATOR_OPTIONS,
  EMPTY_RULES,
  ERROR_OPERATOR_OPTIONS,
  FORMULA_OPERATOR_OPTIONS,
  RANKED_OPERATOR_OPTIONS,
  TEXT_OPERATOR_OPTIONS,
  dateInputValueFromDate,
  formatColorScaleStopValue,
  formatDateOperandForInput,
  formatNumberOperandForInput,
  formatRuleRanges,
  formatTextOperandForInput,
  getColorScaleStopType,
  getRulePickerGroupIdForOperator,
  hasExplicitFalseTextStyle,
  hasPreservedRegularStyleOutput,
  isCellValueOperator,
  isDateOperator,
  isFormulaOperand,
  isFormulaOperandInput,
  isFormulaOperator,
  isRankedValueOperator,
  isRelativeDateOperator,
  isTextOperator,
  isTwoValueOperator,
  isValidColorScaleStopInput,
  isValidDateOperandInput,
  isValidNumberOperandInput,
  isValidRankedValueInput,
  isValidTextOperandInput,
  localizeConditionalFormulaForUi,
  mapTextConditionOption,
  mapTextOperatorToConditionOption,
  normalizeConditionalFormulaInputForUi,
  parseDateInputValue,
  shouldShowOperandError,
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

interface ConditionalFormatPanelProps {
  onClose: () => void;
}

type ConditionalFormatFormMode = "new" | "edit" | null;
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
  const [operator, setOperator] = useState<ConditionalFormatConditionOption>("greaterThan");
  const [threshold, setThreshold] = useState("0");
  const [threshold2, setThreshold2] = useState("0");
  const [textValue, setTextValue] = useState("");
  const [formulaValue, setFormulaValue] = useState("=");
  const [dateValue, setDateValue] = useState(() => dateInputValueFromDate(new Date()));
  const [fillColor, setFillColor] = useState<string | undefined>(DEFAULT_FILL_COLOR);
  const [textColor, setTextColor] = useState<string | undefined>(DEFAULT_TEXT_COLOR);
  const [styleBold, setStyleBold] = useState(false);
  const [styleItalic, setStyleItalic] = useState(false);
  const [styleUnderline, setStyleUnderline] = useState(false);
  const [styleStrikethrough, setStyleStrikethrough] = useState(false);
  const [fontFamily, setFontFamily] = useState<string | undefined>(undefined);
  const [fontSize, setFontSize] = useState<number | undefined>(undefined);
  const [wrapStyle, setWrapStyle] = useState<CellWrapStyle | undefined>(undefined);
  const [displayFormat, setDisplayFormat] = useState<string | undefined>(undefined);
  const [horizontalAlign, setHorizontalAlign] = useState<CellFormat["align"] | undefined>(undefined);
  const [verticalAlign, setVerticalAlign] = useState<CellFormat["verticalAlign"] | undefined>(undefined);
  const [stopIfTrue, setStopIfTrue] = useState(false);
  const [minColor, setMinColor] = useState(DEFAULT_COLOR_SCALE_MIN_COLOR);
  const [midColor, setMidColor] = useState(DEFAULT_COLOR_SCALE_MID_COLOR);
  const [maxColor, setMaxColor] = useState(DEFAULT_COLOR_SCALE_MAX_COLOR);
  const [dataBarColor, setDataBarColor] = useState(DEFAULT_DATA_BAR_COLOR);
  const [dataBarNegativeColor, setDataBarNegativeColor] = useState(DEFAULT_DATA_BAR_NEGATIVE_COLOR);
  const [dataBarAxisColor, setDataBarAxisColor] = useState(DEFAULT_DATA_BAR_AXIS_COLOR);
  const [dataBarShowValue, setDataBarShowValue] = useState(true);
  const [colorScaleStops, setColorScaleStops] = useState<"2" | "3">("2");
  const [minStopType, setMinStopType] = useState<ColorScaleStopType>("min");
  const [minStopValue, setMinStopValue] = useState("");
  const [midStopType, setMidStopType] = useState<ColorScaleStopType>("mid");
  const [midStopValue, setMidStopValue] = useState("");
  const [maxStopType, setMaxStopType] = useState<ColorScaleStopType>("max");
  const [maxStopValue, setMaxStopValue] = useState("");
  const [rankedValue, setRankedValue] = useState("10");
  const [rankedMode, setRankedMode] = useState<"count" | "percent">("count");
  const [rangeText, setRangeText] = useState(getCurrentSelectionRangeText);
  const [formMode, setFormMode] = useState<ConditionalFormatFormMode>(null);
  const [editingRuleId, setEditingRuleId] = useState<string | null>(null);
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
  const editingRule = formMode === "edit" && editingRuleId
    ? allRules.find((rule) => rule.id === editingRuleId)
    : null;
  const parsedRanges = useMemo(
    () => parseConditionalFormatRangeText(rangeText, rangeSeparator),
    [rangeSeparator, rangeText],
  );
  const needsNumericValue = isCellValueOperator(operator);
  const needsSecondThreshold = isCellValueOperator(operator) && isTwoValueOperator(operator);
  const needsTextValue = isTextOperator(operator);
  const needsFormulaValue = isFormulaOperator(operator);
  const needsDateValue = isDateOperator(operator) && !isRelativeDateOperator(operator);
  const needsColorScale = operator === "colorScale";
  const needsDataBar = operator === "dataBar";
  const needsRankedValue = isRankedValueOperator(operator);
  const editingRegularFormat = formMode === "edit"
    && editingRule
    && editingRule.condition.type !== "colorScale"
    && editingRule.condition.type !== "dataBar"
    ? editingRule.format
    : undefined;
  const regularStyleOutputInvalid = !needsColorScale
    && !needsDataBar
    && !fillColor
    && !textColor
    && !styleBold
    && !styleItalic
    && !styleUnderline
    && !styleStrikethrough
    && !fontFamily
    && fontSize === undefined
    && !wrapStyle
    && !displayFormat
    && !horizontalAlign
    && !verticalAlign
    && !hasExplicitFalseTextStyle(editingRegularFormat)
    && !hasPreservedRegularStyleOutput(editingRegularFormat);
  const rangeInvalid = parsedRanges === null;
  const thresholdInvalid = needsNumericValue
    && !isValidNumberOperandInput(threshold);
  const threshold2Invalid = needsSecondThreshold
    && !isValidNumberOperandInput(threshold2);
  const textValueInvalid = needsTextValue
    && !isValidTextOperandInput(textValue);
  const formulaValueInvalid = needsFormulaValue
    && normalizeConditionalFormulaInputForUi(formulaValue) === null;
  const dateValueInvalid = needsDateValue
    && !isValidDateOperandInput(dateValue);
  const rankedValueInvalid = needsRankedValue && !isValidRankedValueInput(rankedValue, rankedMode);
  const minStopInvalid = (needsColorScale || needsDataBar)
    && !isValidColorScaleStopInput(minStopType, minStopValue);
  const midStopInvalid = needsColorScale
    && colorScaleStops === "3"
    && !isValidColorScaleStopInput(midStopType, midStopValue);
  const maxStopInvalid = (needsColorScale || needsDataBar)
    && !isValidColorScaleStopInput(maxStopType, maxStopValue);
  const thresholdErrorVisible = shouldShowOperandError(threshold, thresholdInvalid);
  const threshold2ErrorVisible = shouldShowOperandError(threshold2, threshold2Invalid);
  const textValueErrorVisible = shouldShowOperandError(textValue, textValueInvalid);
  const formulaValueErrorVisible = shouldShowOperandError(formulaValue, formulaValueInvalid);
  const dateValueErrorVisible = shouldShowOperandError(dateValue, dateValueInvalid);
  const canApply = !thresholdInvalid
    && !threshold2Invalid
    && !textValueInvalid
    && !formulaValueInvalid
    && !dateValueInvalid
    && !rankedValueInvalid
    && !minStopInvalid
    && !midStopInvalid
    && !maxStopInvalid
    && !regularStyleOutputInvalid
    && !rangeInvalid;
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

  const getReferenceTargetValue = (target: ConditionalFormatReferenceTarget): string => {
    switch (target) {
      case "applyRange":
        return rangeText;
      case "threshold":
        return threshold;
      case "threshold2":
        return threshold2;
      case "textValue":
        return textValue;
      case "dateValue":
        return dateValue;
      case "formulaValue":
        return formulaValue;
      case "minStopValue":
        return minStopValue;
      case "midStopValue":
        return midStopValue;
      case "maxStopValue":
        return maxStopValue;
    }
  };

  const setReferenceTargetValue = (
    target: ConditionalFormatReferenceTarget,
    value: string,
  ) => {
    switch (target) {
      case "applyRange":
        setRangeText(value);
        return;
      case "threshold":
        setThreshold(value);
        return;
      case "threshold2":
        setThreshold2(value);
        return;
      case "textValue":
        setTextValue(value);
        return;
      case "dateValue":
        setDateValue(value);
        return;
      case "formulaValue":
        setFormulaValue(value);
        return;
      case "minStopValue":
        if (isFormulaOperandInput(value.trim())) {
          setMinStopType("formula");
        }
        setMinStopValue(value);
        return;
      case "midStopValue":
        if (isFormulaOperandInput(value.trim())) {
          setMidStopType("formula");
        }
        setMidStopValue(value);
        return;
      case "maxStopValue":
        if (isFormulaOperandInput(value.trim())) {
          setMaxStopType("formula");
        }
        setMaxStopValue(value);
        return;
    }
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
    dateValue,
    decimalSeparator,
    formMode,
    formulaValue,
    locale,
    maxStopValue,
    midStopValue,
    minStopValue,
    parsedRanges,
    rangeText,
    textValue,
    threshold,
    threshold2,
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
    if (formMode === "edit" && editingRuleId && !editingRule) {
      setFormMode(null);
      setEditingRuleId(null);
    }
  }, [editingRule, editingRuleId, formMode]);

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
    setEditingRuleId(null);
    setOperator("greaterThan");
    setThreshold("0");
    setThreshold2("0");
    setTextValue("");
    setFormulaValue("=");
    setDateValue(dateInputValueFromDate(new Date()));
    setRangeText(getCurrentSelectionRangeText());
    setActiveReferenceTarget(null);
    selectionCaptureBaselineRef.current = null;
    formulaReferenceEditRef.current = null;
    setFillColor(DEFAULT_FILL_COLOR);
    setTextColor(DEFAULT_TEXT_COLOR);
    setStyleBold(false);
    setStyleItalic(false);
    setStyleUnderline(false);
    setStyleStrikethrough(false);
    setFontFamily(undefined);
    setFontSize(undefined);
    setWrapStyle(undefined);
    setDisplayFormat(undefined);
    setHorizontalAlign(undefined);
    setVerticalAlign(undefined);
    setStopIfTrue(false);
    setMinColor(DEFAULT_COLOR_SCALE_MIN_COLOR);
    setMidColor(DEFAULT_COLOR_SCALE_MID_COLOR);
    setMaxColor(DEFAULT_COLOR_SCALE_MAX_COLOR);
    setDataBarColor(DEFAULT_DATA_BAR_COLOR);
    setDataBarNegativeColor(DEFAULT_DATA_BAR_NEGATIVE_COLOR);
    setDataBarAxisColor(DEFAULT_DATA_BAR_AXIS_COLOR);
    setDataBarShowValue(true);
    setColorScaleStops("2");
    setMinStopType("min");
    setMinStopValue("");
    setMidStopType("mid");
    setMidStopValue("");
    setMaxStopType("max");
    setMaxStopValue("");
    setRankedValue("10");
    setRankedMode("count");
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
    setHorizontalAlign((current) => (current === nextAlign ? undefined : nextAlign));
  };

  const toggleVerticalAlign = (nextAlign: NonNullable<CellFormat["verticalAlign"]>) => {
    clearReferenceTarget();
    setVerticalAlign((current) => (current === nextAlign ? undefined : nextAlign));
  };

  const selectColorScaleStopType = (
    target: "min" | "mid" | "max",
    stopType: ColorScaleStopType,
  ) => {
    clearReferenceTarget();
    const setType = target === "min"
      ? setMinStopType
      : target === "mid"
        ? setMidStopType
        : setMaxStopType;
    const setValue = target === "min"
      ? setMinStopValue
      : target === "mid"
        ? setMidStopValue
        : setMaxStopValue;
    setType(stopType);
    if (stopType === "formula") {
      setValue((value) => isFormulaOperandInput(value.trim()) ? value : "=");
      return;
    }
    if (stopType === "number") {
      setValue((value) => Number.isFinite(Number(value.trim())) ? value : "0");
      return;
    }
    if (stopType === "percent" || stopType === "percentile") {
      setValue((value) => {
        const numericValue = Number(value.trim());
        if (Number.isFinite(numericValue) && numericValue >= 0 && numericValue <= 100) {
          return value;
        }
        return target === "min" ? "0" : target === "max" ? "100" : "50";
      });
      return;
    }
    setValue("");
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

  const buildFormulaOperand = (value: string): ConditionalFormatFormulaOperand | null => {
    const formula = normalizeConditionalFormulaInputForUi(value);
    return formula ? { kind: "formula", formula } : null;
  };

  const buildNumberOperand = (value: string): ConditionalFormatNumberOperand | null => {
    const trimmed = value.trim();
    if (isFormulaOperandInput(trimmed)) {
      return buildFormulaOperand(trimmed);
    }
    const numericValue = Number(trimmed);
    return trimmed.length > 0 && Number.isFinite(numericValue) ? numericValue : null;
  };

  const buildTextOperand = (value: string): ConditionalFormatTextOperand | null => {
    const trimmed = value.trim();
    if (isFormulaOperandInput(trimmed)) {
      return buildFormulaOperand(trimmed);
    }
    return trimmed.length > 0 ? trimmed : null;
  };

  const buildDateOperand = (value: string): ConditionalFormatNumberOperand | null => {
    const trimmed = value.trim();
    if (isFormulaOperandInput(trimmed)) {
      return buildFormulaOperand(trimmed);
    }
    return parseDateInputValue(trimmed);
  };

  const buildColorScaleStop = (
    stopType: ColorScaleStopType,
    value: string,
  ): ConditionalFormatColorScaleStop | null => {
    switch (stopType) {
      case "min":
      case "mid":
      case "max":
        return { type: stopType };
      case "number": {
        const numericValue = Number(value.trim());
        return Number.isFinite(numericValue) ? { type: "number", value: numericValue } : null;
      }
      case "percent":
      case "percentile":
      {
        const numericValue = Number(value.trim());
        return Number.isFinite(numericValue) && numericValue >= 0 && numericValue <= 100
          ? { type: stopType, value: numericValue }
          : null;
      }
      case "formula": {
        const formula = buildFormulaOperand(value);
        return formula ? { type: "formula", value: formula } : null;
      }
    }
  };

  const buildDataBarStop = (
    stopType: ColorScaleStopType,
    value: string,
  ): ConditionalFormatDataBarStop | null => {
    if (stopType === "mid") return null;
    const stop = buildColorScaleStop(stopType, value);
    return stop && stop.type !== "mid" ? stop : null;
  };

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

  const buildCondition = (): ConditionalFormatCondition | null => {
    if (isCellValueOperator(operator)) {
      const value = buildNumberOperand(threshold);
      if (value === null) return null;
      if (isTwoValueOperator(operator)) {
        const value2 = buildNumberOperand(threshold2);
        if (value2 === null) return null;
        return {
          type: "cellValue",
          operator,
          value,
          value2,
        };
      }

      return {
        type: "cellValue",
        operator,
        value,
      };
    }

    const textOperator = mapTextConditionOption(operator);
    if (textOperator) {
      const value = buildTextOperand(textValue);
      if (value === null) return null;
      return {
        type: "text",
        operator: textOperator,
        value,
      };
    }

    switch (operator) {
      case "blank":
        return {
          type: "blank",
          operator: "blank",
        };
      case "nonBlank":
        return {
          type: "blank",
          operator: "nonBlank",
        };
      case "error":
        return {
          type: "error",
          operator: "error",
        };
      case "nonError":
        return {
          type: "error",
          operator: "nonError",
        };
      case "duplicateValues":
        return {
          type: "duplicateValues",
          operator: "duplicate",
        };
      case "uniqueValues":
        return {
          type: "duplicateValues",
          operator: "unique",
        };
      case "colorScale":
      {
        const min = buildColorScaleStop(minStopType, minStopValue);
        const mid = colorScaleStops === "3" ? buildColorScaleStop(midStopType, midStopValue) : null;
        const max = buildColorScaleStop(maxStopType, maxStopValue);
        if (!min || !max || (colorScaleStops === "3" && !mid)) return null;
        return {
          type: "colorScale",
          minColor,
          ...(min.type === "min" ? {} : { min }),
          ...(colorScaleStops === "3" ? { midColor } : {}),
          ...(colorScaleStops === "3" && mid && mid.type !== "mid" ? { mid } : {}),
          maxColor,
          ...(max.type === "max" ? {} : { max }),
        };
      }
      case "dataBar":
      {
        const min = buildDataBarStop(minStopType, minStopValue);
        const max = buildDataBarStop(maxStopType, maxStopValue);
        if (!min || !max) return null;
        return {
          type: "dataBar",
          color: dataBarColor,
          ...(dataBarNegativeColor === DEFAULT_DATA_BAR_NEGATIVE_COLOR
            ? {}
            : { negativeColor: dataBarNegativeColor }),
          ...(dataBarAxisColor === DEFAULT_DATA_BAR_AXIS_COLOR
            ? {}
            : { axisColor: dataBarAxisColor }),
          ...(min.type === "min" ? {} : { min }),
          ...(max.type === "max" ? {} : { max }),
          ...(dataBarShowValue ? {} : { showValue: false }),
        };
      }
      case "topRankedValues":
      case "bottomRankedValues":
        return {
          type: "rankedValues",
          direction: operator === "topRankedValues" ? "top" : "bottom",
          mode: rankedMode,
          value: rankedMode === "count"
            ? Math.floor(Number(rankedValue.trim()))
            : Number(rankedValue.trim()),
        };
      case "aboveAverage":
      case "belowAverage":
      case "atOrAboveAverage":
      case "atOrBelowAverage":
        return {
          type: "averageValues",
          operator,
        };
      case "customFormula":
      {
        const formula = normalizeConditionalFormulaInputForUi(formulaValue);
        if (!formula) return null;
        return {
          type: "formula",
          formula,
        };
      }
      default:
        break;
    }

    if (isDateOperator(operator)) {
      if (isRelativeDateOperator(operator)) {
        return {
          type: "date",
          operator,
        };
      }
      const value = buildDateOperand(dateValue);
      if (value === null) return null;
      return {
        type: "date",
        operator,
        value,
      };
    }

    return null;
  };

  const beginEdit = (rule: ConditionalFormatRule) => {
    setFormMode("edit");
    setEditingRuleId(rule.id);
    setRangeText(formatRuleRanges(rule, rangeSeparator));
    setActiveReferenceTarget(null);
    selectionCaptureBaselineRef.current = null;
    formulaReferenceEditRef.current = null;
    setMinColor(DEFAULT_COLOR_SCALE_MIN_COLOR);
    setMidColor(DEFAULT_COLOR_SCALE_MID_COLOR);
    setMaxColor(DEFAULT_COLOR_SCALE_MAX_COLOR);
    setDataBarColor(DEFAULT_DATA_BAR_COLOR);
    setDataBarNegativeColor(DEFAULT_DATA_BAR_NEGATIVE_COLOR);
    setDataBarAxisColor(DEFAULT_DATA_BAR_AXIS_COLOR);
    setDataBarShowValue(true);
    setColorScaleStops("2");
    setMinStopType("min");
    setMinStopValue("");
    setMidStopType("mid");
    setMidStopValue("");
    setMaxStopType("max");
    setMaxStopValue("");
    setRankedValue("10");
    setRankedMode("count");
    switch (rule.condition.type) {
      case "cellValue":
        setOperator(rule.condition.operator);
        setThreshold(formatNumberOperandForInput(rule.condition.value));
        setTextValue("");
        setFormulaValue("=");
        setDateValue(dateInputValueFromDate(new Date()));
        switch (rule.condition.operator) {
          case "between":
          case "notBetween":
            setThreshold2(formatNumberOperandForInput(rule.condition.value2));
            break;
          default:
            setThreshold2("0");
            break;
        }
        break;
      case "text":
        setOperator(mapTextOperatorToConditionOption(rule.condition.operator));
        setThreshold("0");
        setThreshold2("0");
        setTextValue(formatTextOperandForInput(rule.condition.value));
        setFormulaValue("=");
        setDateValue(dateInputValueFromDate(new Date()));
        break;
      case "blank":
        setOperator(rule.condition.operator);
        setThreshold("0");
        setThreshold2("0");
        setTextValue("");
        setFormulaValue("=");
        setDateValue(dateInputValueFromDate(new Date()));
        break;
      case "error":
        setOperator(rule.condition.operator);
        setThreshold("0");
        setThreshold2("0");
        setTextValue("");
        setFormulaValue("=");
        setDateValue(dateInputValueFromDate(new Date()));
        break;
      case "duplicateValues":
        setOperator(rule.condition.operator === "duplicate" ? "duplicateValues" : "uniqueValues");
        setThreshold("0");
        setThreshold2("0");
        setTextValue("");
        setFormulaValue("=");
        setDateValue(dateInputValueFromDate(new Date()));
        break;
      case "colorScale":
        setOperator("colorScale");
        setThreshold("0");
        setThreshold2("0");
        setTextValue("");
        setFormulaValue("=");
        setDateValue(dateInputValueFromDate(new Date()));
        setMinColor(rule.condition.minColor);
        setMidColor(rule.condition.midColor ?? DEFAULT_COLOR_SCALE_MID_COLOR);
        setMaxColor(rule.condition.maxColor);
        setColorScaleStops(rule.condition.midColor ? "3" : "2");
        setMinStopType(getColorScaleStopType(rule.condition.min, "min"));
        setMinStopValue(formatColorScaleStopValue(rule.condition.min));
        setMidStopType(getColorScaleStopType(rule.condition.mid, "mid"));
        setMidStopValue(formatColorScaleStopValue(rule.condition.mid));
        setMaxStopType(getColorScaleStopType(rule.condition.max, "max"));
        setMaxStopValue(formatColorScaleStopValue(rule.condition.max));
        break;
      case "dataBar":
        setOperator("dataBar");
        setThreshold("0");
        setThreshold2("0");
        setTextValue("");
        setFormulaValue("=");
        setDateValue(dateInputValueFromDate(new Date()));
        setDataBarColor(rule.condition.color);
        setDataBarNegativeColor(rule.condition.negativeColor ?? DEFAULT_DATA_BAR_NEGATIVE_COLOR);
        setDataBarAxisColor(rule.condition.axisColor ?? DEFAULT_DATA_BAR_AXIS_COLOR);
        setDataBarShowValue(rule.condition.showValue !== false);
        setMinStopType(getColorScaleStopType(rule.condition.min, "min"));
        setMinStopValue(formatColorScaleStopValue(rule.condition.min));
        setMaxStopType(getColorScaleStopType(rule.condition.max, "max"));
        setMaxStopValue(formatColorScaleStopValue(rule.condition.max));
        break;
      case "rankedValues":
        setOperator(rule.condition.direction === "top" ? "topRankedValues" : "bottomRankedValues");
        setThreshold("0");
        setThreshold2("0");
        setTextValue("");
        setFormulaValue("=");
        setDateValue(dateInputValueFromDate(new Date()));
        setRankedValue(String(rule.condition.value));
        setRankedMode(rule.condition.mode);
        break;
      case "averageValues":
        setOperator(rule.condition.operator);
        setThreshold("0");
        setThreshold2("0");
        setTextValue("");
        setFormulaValue("=");
        setDateValue(dateInputValueFromDate(new Date()));
        break;
      case "formula":
        setOperator("customFormula");
        setThreshold("0");
        setThreshold2("0");
        setTextValue("");
        setFormulaValue(localizeConditionalFormulaForUi(rule.condition.formula));
        setDateValue(dateInputValueFromDate(new Date()));
        break;
      case "date":
        setOperator(rule.condition.operator);
        setThreshold("0");
        setThreshold2("0");
        setTextValue("");
        setFormulaValue("=");
        setDateValue("value" in rule.condition
          ? formatDateOperandForInput(rule.condition.value)
          : dateInputValueFromDate(new Date()));
        break;
    }
    setFillColor(rule.format.bgColor);
    setTextColor(rule.format.textColor);
    setStyleBold(rule.format.bold === true);
    setStyleItalic(rule.format.italic === true);
    setStyleUnderline(rule.format.underline === true);
    setStyleStrikethrough(rule.format.strikethrough === true);
    if (rule.condition.type !== "colorScale" && rule.condition.type !== "dataBar") {
      setFontFamily(rule.format.fontFamily);
      setFontSize(rule.format.fontSize);
      setWrapStyle(rule.format.wrapStyle);
      setDisplayFormat(rule.format.displayFormat);
      setHorizontalAlign(rule.format.align);
      setVerticalAlign(rule.format.verticalAlign);
    } else {
      setFontFamily(undefined);
      setFontSize(undefined);
      setWrapStyle(undefined);
      setDisplayFormat(undefined);
      setHorizontalAlign(undefined);
      setVerticalAlign(undefined);
    }
    setStopIfTrue(rule.stopIfTrue === true);
  };

  const buildRegularRuleFormat = (): Partial<CellFormat> => {
    const existingFormat = editingRegularFormat;
    const format: Partial<CellFormat> = {
      ...(existingFormat ?? {}),
    };

    if (fillColor) {
      format.bgColor = fillColor;
    } else {
      delete format.bgColor;
    }

    if (textColor) {
      format.textColor = textColor;
    } else {
      delete format.textColor;
    }

    if (styleBold) format.bold = true;
    else if (existingFormat?.bold === false) format.bold = false;
    else delete format.bold;

    if (styleItalic) format.italic = true;
    else if (existingFormat?.italic === false) format.italic = false;
    else delete format.italic;

    if (styleUnderline) format.underline = true;
    else if (existingFormat?.underline === false) format.underline = false;
    else delete format.underline;

    if (styleStrikethrough) format.strikethrough = true;
    else if (existingFormat?.strikethrough === false) format.strikethrough = false;
    else delete format.strikethrough;

    if (fontFamily) {
      format.fontFamily = fontFamily;
    } else {
      delete format.fontFamily;
    }

    if (fontSize !== undefined) {
      format.fontSize = fontSize;
    } else {
      delete format.fontSize;
    }

    if (wrapStyle) {
      format.wrapStyle = wrapStyle;
    } else {
      delete format.wrapStyle;
    }

    if (displayFormat) {
      format.displayFormat = displayFormat;
      delete format.displayFormatSource;
    } else {
      delete format.displayFormat;
      delete format.displayFormatSource;
    }

    if (horizontalAlign) {
      format.align = horizontalAlign;
    } else {
      delete format.align;
    }

    if (verticalAlign) {
      format.verticalAlign = verticalAlign;
    } else {
      delete format.verticalAlign;
    }

    return format;
  };

  const submitRule = () => {
    if (!canApply || !parsedRanges) return;
    const condition = buildCondition();
    if (!condition) return;
    const format: Partial<CellFormat> = condition.type === "colorScale"
      ? { bgColor: minColor }
      : condition.type === "dataBar"
        ? {}
        : buildRegularRuleFormat();

    if (formMode === "edit" && editingRuleId) {
      const updated = updateConditionalFormatRule(
        editingRuleId,
        condition,
        format,
        parsedRanges,
        stopIfTrue,
      );
      if (updated) {
        closeForm();
      }
      return;
    }

    const added = addConditionalFormatRule(condition, format, parsedRanges, stopIfTrue);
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
