import { useEffect, useMemo, useState } from "react";
import { coordToLabel, labelToCoord } from "../engine/core/cell-address";
import type {
  CellCoord,
  CellFormat,
  CellRange,
  ConditionalFormatCellValueOperator,
  ConditionalFormatCondition,
  ConditionalFormatRule,
  ConditionalFormatTextOperator,
  SelectionRange,
} from "../engine/core/types";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import {
  AddIcon,
  DeleteIcon,
  MoveDownIcon,
  MoveUpIcon,
} from "./icons";
import { useUiStrings } from "./ui-i18n";

interface ConditionalFormatPanelProps {
  onClose: () => void;
}

type ConditionalFormatFormMode = "new" | "edit" | null;
type ConditionalFormatConditionOption =
  | ConditionalFormatCellValueOperator
  | "textContains"
  | "textDoesNotContain"
  | "textBeginsWith"
  | "textEndsWith"
  | "textEqualTo"
  | "blank"
  | "nonBlank";

const DEFAULT_FILL_COLOR = "#fce8e6";
const DEFAULT_TEXT_COLOR = "#a50e0e";
const EMPTY_RULES: ConditionalFormatRule[] = [];
const CELL_VALUE_OPERATOR_OPTIONS: ConditionalFormatCellValueOperator[] = [
  "greaterThan",
  "greaterThanOrEqual",
  "lessThan",
  "lessThanOrEqual",
  "equalTo",
  "notEqualTo",
  "between",
  "notBetween",
];
const TEXT_OPERATOR_OPTIONS: ConditionalFormatConditionOption[] = [
  "textContains",
  "textDoesNotContain",
  "textBeginsWith",
  "textEndsWith",
  "textEqualTo",
];
const BLANK_OPERATOR_OPTIONS: ConditionalFormatConditionOption[] = [
  "blank",
  "nonBlank",
];

function isTwoValueOperator(
  operator: ConditionalFormatCellValueOperator,
): operator is "between" | "notBetween" {
  return operator === "between" || operator === "notBetween";
}

function isCellValueOperator(
  operator: ConditionalFormatConditionOption,
): operator is ConditionalFormatCellValueOperator {
  return CELL_VALUE_OPERATOR_OPTIONS.includes(operator as ConditionalFormatCellValueOperator);
}

function isTextOperator(operator: ConditionalFormatConditionOption): boolean {
  return TEXT_OPERATOR_OPTIONS.includes(operator);
}

function mapTextConditionOption(
  operator: ConditionalFormatConditionOption,
): ConditionalFormatTextOperator | null {
  switch (operator) {
    case "textContains":
      return "contains";
    case "textDoesNotContain":
      return "notContains";
    case "textBeginsWith":
      return "beginsWith";
    case "textEndsWith":
      return "endsWith";
    case "textEqualTo":
      return "equalTo";
    default:
      return null;
  }
}

function mapTextOperatorToConditionOption(
  operator: ConditionalFormatTextOperator,
): ConditionalFormatConditionOption {
  switch (operator) {
    case "contains":
      return "textContains";
    case "notContains":
      return "textDoesNotContain";
    case "beginsWith":
      return "textBeginsWith";
    case "endsWith":
      return "textEndsWith";
    case "equalTo":
      return "textEqualTo";
  }
}

function formatRange(range: Pick<CellRange, "start" | "end">): string {
  const start = coordToLabel(range.start);
  const end = coordToLabel(range.end);
  return start === end ? start : `${start}:${end}`;
}

function formatRanges(ranges: Array<Pick<CellRange, "start" | "end">>): string {
  return ranges.map(formatRange).join(", ");
}

function formatRuleRanges(rule: ConditionalFormatRule): string {
  return formatRanges(rule.ranges);
}

function normalizeCellRef(ref: string): string {
  return ref.trim().replace(/\$/g, "");
}

function isCoordInGrid(coord: CellCoord, config: { rows: number; cols: number }): boolean {
  return (
    coord.row >= 0
    && coord.col >= 0
    && coord.row < config.rows
    && coord.col < config.cols
  );
}

function parseRangePart(part: string, config: { rows: number; cols: number }): SelectionRange | null {
  if (part.includes("!")) return null;

  const refs = part.split(":");
  if (refs.length > 2) return null;

  const start = labelToCoord(normalizeCellRef(refs[0] ?? ""));
  const end = labelToCoord(normalizeCellRef(refs[1] ?? refs[0] ?? ""));
  if (!start || !end) return null;
  if (!isCoordInGrid(start, config) || !isCoordInGrid(end, config)) return null;

  return { start, end };
}

function parseRangeText(text: string, config: { rows: number; cols: number }): SelectionRange[] | null {
  const parts = text.split(",").map((part) => part.trim());
  if (parts.length === 0 || parts.some((part) => part.length === 0)) return null;

  const ranges: SelectionRange[] = [];
  for (const part of parts) {
    const range = parseRangePart(part, config);
    if (!range) return null;
    ranges.push(range);
  }
  return ranges;
}

export function ConditionalFormatPanel({ onClose }: ConditionalFormatPanelProps) {
  const { t } = useUiStrings();
  const config = useSpreadsheetStore((s) => s.config);
  const selectionRanges = useSpreadsheetStore((s) => s.selection.ranges);
  const rules = useSpreadsheetStore(
    (s) => s.sheets[s.activeSheetId]?.conditionalFormats ?? EMPTY_RULES,
  );
  const addConditionalFormatRule = useSpreadsheetStore((s) => s.addConditionalFormatRule);
  const updateConditionalFormatRule = useSpreadsheetStore((s) => s.updateConditionalFormatRule);
  const deleteConditionalFormatRule = useSpreadsheetStore((s) => s.deleteConditionalFormatRule);
  const moveConditionalFormatRule = useSpreadsheetStore((s) => s.moveConditionalFormatRule);
  const [operator, setOperator] = useState<ConditionalFormatConditionOption>("greaterThan");
  const [threshold, setThreshold] = useState("0");
  const [threshold2, setThreshold2] = useState("0");
  const [textValue, setTextValue] = useState("");
  const [fillColor, setFillColor] = useState(DEFAULT_FILL_COLOR);
  const [textColor, setTextColor] = useState(DEFAULT_TEXT_COLOR);
  const [rangeText, setRangeText] = useState(() => formatRanges(selectionRanges));
  const [rangeTouched, setRangeTouched] = useState(false);
  const [selectionBaselineText, setSelectionBaselineText] = useState(() => formatRanges(selectionRanges));
  const [selectionTrackingStarted, setSelectionTrackingStarted] = useState(false);
  const [formMode, setFormMode] = useState<ConditionalFormatFormMode>(null);
  const [editingRuleId, setEditingRuleId] = useState<string | null>(null);
  const editingRule = formMode === "edit" && editingRuleId
    ? rules.find((rule) => rule.id === editingRuleId)
    : null;
  const selectionRangeText = formatRanges(selectionRanges);
  const parsedRanges = useMemo(
    () => parseRangeText(rangeText, config),
    [config, rangeText],
  );
  const thresholdNumber = Number(threshold);
  const thresholdNumber2 = Number(threshold2);
  const needsNumericValue = isCellValueOperator(operator);
  const needsSecondThreshold = isCellValueOperator(operator) && isTwoValueOperator(operator);
  const needsTextValue = isTextOperator(operator);
  const rangeInvalid = parsedRanges === null;
  const canApply = (!needsNumericValue || Number.isFinite(thresholdNumber))
    && (!needsSecondThreshold || Number.isFinite(thresholdNumber2))
    && (!needsTextValue || textValue.trim().length > 0)
    && !rangeInvalid;
  const formTitle = formMode === "edit"
    ? t("conditionalFormat.editRule")
    : t("conditionalFormat.newRule");

  useEffect(() => {
    if (rangeTouched) return;

    if (formMode !== "edit") {
      setSelectionBaselineText(selectionRangeText);
      setSelectionTrackingStarted(false);
      setRangeText(selectionRangeText);
      return;
    }

    if (selectionTrackingStarted || selectionRangeText !== selectionBaselineText) {
      setSelectionTrackingStarted(true);
      setRangeText(selectionRangeText);
    }
  }, [
    formMode,
    rangeTouched,
    selectionBaselineText,
    selectionRangeText,
    selectionTrackingStarted,
  ]);

  useEffect(() => {
    if (formMode === "edit" && editingRuleId && !editingRule) {
      setFormMode(null);
      setEditingRuleId(null);
    }
  }, [editingRule, editingRuleId, formMode]);

  const resetFormFields = () => {
    setEditingRuleId(null);
    setOperator("greaterThan");
    setThreshold("0");
    setThreshold2("0");
    setTextValue("");
    setRangeText(selectionRangeText);
    setRangeTouched(false);
    setSelectionBaselineText(selectionRangeText);
    setSelectionTrackingStarted(false);
    setFillColor(DEFAULT_FILL_COLOR);
    setTextColor(DEFAULT_TEXT_COLOR);
  };

  const openNewForm = () => {
    resetFormFields();
    setFormMode("new");
  };

  const closeForm = () => {
    setFormMode(null);
    resetFormFields();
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
    }
  };

  const getRuleSummary = (rule: ConditionalFormatRule) => {
    switch (rule.condition.type) {
      case "cellValue":
        switch (rule.condition.operator) {
          case "greaterThan":
            return t("conditionalFormat.ruleSummary.greaterThan", { value: String(rule.condition.value) });
          case "greaterThanOrEqual":
            return t("conditionalFormat.ruleSummary.greaterThanOrEqual", { value: String(rule.condition.value) });
          case "lessThan":
            return t("conditionalFormat.ruleSummary.lessThan", { value: String(rule.condition.value) });
          case "lessThanOrEqual":
            return t("conditionalFormat.ruleSummary.lessThanOrEqual", { value: String(rule.condition.value) });
          case "equalTo":
            return t("conditionalFormat.ruleSummary.equalTo", { value: String(rule.condition.value) });
          case "notEqualTo":
            return t("conditionalFormat.ruleSummary.notEqualTo", { value: String(rule.condition.value) });
          case "between":
            return t("conditionalFormat.ruleSummary.between", {
              value: String(rule.condition.value),
              value2: String(rule.condition.value2),
            });
          case "notBetween":
            return t("conditionalFormat.ruleSummary.notBetween", {
              value: String(rule.condition.value),
              value2: String(rule.condition.value2),
            });
        }
      case "text":
        switch (rule.condition.operator) {
          case "contains":
            return t("conditionalFormat.ruleSummary.textContains", { value: rule.condition.value });
          case "notContains":
            return t("conditionalFormat.ruleSummary.textDoesNotContain", { value: rule.condition.value });
          case "beginsWith":
            return t("conditionalFormat.ruleSummary.textBeginsWith", { value: rule.condition.value });
          case "endsWith":
            return t("conditionalFormat.ruleSummary.textEndsWith", { value: rule.condition.value });
          case "equalTo":
            return t("conditionalFormat.ruleSummary.textEqualTo", { value: rule.condition.value });
        }
      case "blank":
        switch (rule.condition.operator) {
          case "blank":
            return t("conditionalFormat.ruleSummary.blank");
          case "nonBlank":
            return t("conditionalFormat.ruleSummary.nonBlank");
        }
    }
  };

  const buildCondition = (): ConditionalFormatCondition | null => {
    if (isCellValueOperator(operator)) {
      if (!Number.isFinite(thresholdNumber)) return null;
      if (isTwoValueOperator(operator)) {
        if (!Number.isFinite(thresholdNumber2)) return null;
        return {
          type: "cellValue",
          operator,
          value: thresholdNumber,
          value2: thresholdNumber2,
        };
      }

      return {
        type: "cellValue",
        operator,
        value: thresholdNumber,
      };
    }

    const textOperator = mapTextConditionOption(operator);
    if (textOperator) {
      const value = textValue.trim();
      if (value.length === 0) return null;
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
    }

    return null;
  };

  const beginEdit = (rule: ConditionalFormatRule) => {
    setFormMode("edit");
    setEditingRuleId(rule.id);
    setRangeText(formatRuleRanges(rule));
    setRangeTouched(false);
    setSelectionBaselineText(selectionRangeText);
    setSelectionTrackingStarted(false);
    switch (rule.condition.type) {
      case "cellValue":
        setOperator(rule.condition.operator);
        setThreshold(String(rule.condition.value));
        setTextValue("");
        switch (rule.condition.operator) {
          case "between":
          case "notBetween":
            setThreshold2(String(rule.condition.value2));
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
        setTextValue(rule.condition.value);
        break;
      case "blank":
        setOperator(rule.condition.operator);
        setThreshold("0");
        setThreshold2("0");
        setTextValue("");
        break;
    }
    setFillColor(rule.format.bgColor ?? DEFAULT_FILL_COLOR);
    setTextColor(rule.format.textColor ?? DEFAULT_TEXT_COLOR);
  };

  const submitRule = (format: Partial<CellFormat>) => {
    if (!canApply || !parsedRanges) return;
    const condition = buildCondition();
    if (!condition) return;

    if (formMode === "edit" && editingRuleId) {
      const updated = updateConditionalFormatRule(
        editingRuleId,
        condition,
        format,
        parsedRanges,
      );
      if (updated) {
        closeForm();
      }
      return;
    }

    const added = addConditionalFormatRule(condition, format, parsedRanges);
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
        <section className="px-4 py-4">
          <div className="mb-2 flex items-center justify-between">
            <h3 className="text-[13px] font-semibold text-gray-800">
              {t("conditionalFormat.rules")}
            </h3>
            <button
              type="button"
              className="flex h-7 w-7 items-center justify-center rounded-md text-gray-600 hover:bg-gray-100"
              onClick={openNewForm}
              aria-label={t("conditionalFormat.newRule")}
              title={t("conditionalFormat.newRule")}
            >
              <AddIcon />
            </button>
          </div>
          {rules.length === 0 ? (
            <div className="rounded-md border border-dashed border-gray-300 px-3 py-5 text-center text-[13px] text-gray-500">
              {t("conditionalFormat.noRules")}
            </div>
          ) : (
            <ol className="space-y-1.5">
              {rules.map((rule, index) => {
                const summary = getRuleSummary(rule);
                const rangeLabel = t("conditionalFormat.rangeLabel", {
                  range: formatRuleRanges(rule),
                });
                const selected = formMode === "edit" && editingRuleId === rule.id;

                return (
                  <li
                    key={rule.id}
                    className={`rounded-md border ${
                      selected ? "border-blue-300 bg-blue-50" : "border-gray-200 bg-white"
                    }`}
                  >
                    <div className="flex items-center gap-1.5 p-1.5">
                      <button
                        type="button"
                        className="min-w-0 flex-1 rounded px-1.5 py-1 text-left hover:bg-gray-50 focus:outline-none focus:ring-2 focus:ring-blue-500"
                        onClick={() => beginEdit(rule)}
                        aria-label={t("conditionalFormat.editRuleAction", { summary })}
                        title={t("conditionalFormat.editRuleAction", { summary })}
                      >
                        <div className="flex items-center gap-2">
                          <div className="min-w-0 flex-1">
                            <div className="truncate text-[13px] font-medium leading-4 text-gray-900">
                              {summary}
                            </div>
                            <div className="truncate text-[11px] leading-4 text-gray-500">
                              {rangeLabel}
                            </div>
                          </div>
                          <div className="flex shrink-0 items-center gap-1">
                            {rule.format.bgColor ? (
                              <span
                                className="h-3.5 w-3.5 rounded border border-gray-300"
                                style={{ backgroundColor: rule.format.bgColor }}
                                aria-hidden="true"
                              />
                            ) : null}
                            {rule.format.textColor ? (
                              <span
                                className="text-[12px] font-semibold leading-none"
                                style={{ color: rule.format.textColor }}
                                aria-hidden="true"
                              >
                                A
                              </span>
                            ) : null}
                          </div>
                        </div>
                      </button>
                      <div className="flex shrink-0 items-center gap-0.5">
                        <button
                          type="button"
                          className="flex h-6 w-6 items-center justify-center rounded-md text-gray-600 hover:bg-gray-100 disabled:cursor-not-allowed disabled:text-gray-300"
                          onClick={() => moveConditionalFormatRule(rule.id, "up")}
                          disabled={index === 0}
                          aria-label={t("conditionalFormat.moveRuleUpAction", { summary })}
                          title={t("conditionalFormat.moveRuleUpAction", { summary })}
                        >
                          <MoveUpIcon />
                        </button>
                        <button
                          type="button"
                          className="flex h-6 w-6 items-center justify-center rounded-md text-gray-600 hover:bg-gray-100 disabled:cursor-not-allowed disabled:text-gray-300"
                          onClick={() => moveConditionalFormatRule(rule.id, "down")}
                          disabled={index === rules.length - 1}
                          aria-label={t("conditionalFormat.moveRuleDownAction", { summary })}
                          title={t("conditionalFormat.moveRuleDownAction", { summary })}
                        >
                          <MoveDownIcon />
                        </button>
                        <button
                          type="button"
                          className="flex h-6 w-6 items-center justify-center rounded-md text-gray-600 hover:bg-gray-100"
                          onClick={() => deleteConditionalFormatRule(rule.id)}
                          aria-label={t("conditionalFormat.deleteRuleAction", { summary })}
                          title={t("conditionalFormat.deleteRuleAction", { summary })}
                        >
                          <DeleteIcon />
                        </button>
                      </div>
                    </div>
                  </li>
                );
              })}
            </ol>
          )}
        </section>
        {formMode ? (
          <form
            className="mt-auto border-t border-gray-200 px-4 py-4"
            onSubmit={(event) => {
              event.preventDefault();
              submitRule({
                bgColor: fillColor,
                textColor,
              });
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
          <div className="space-y-3">
            <label className="block">
              <span className="mb-1 block text-[13px] font-medium text-gray-700">
                {t("conditionalFormat.applyToRange")}
              </span>
              <input
                type="text"
                className={`h-[32px] w-full rounded-md border px-2 text-[13px] text-gray-800 ${
                  rangeInvalid ? "border-red-400" : "border-gray-300"
                }`}
                value={rangeText}
                onChange={(event) => {
                  setRangeTouched(true);
                  setRangeText(event.target.value);
                }}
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
            <label className="block">
              <span className="mb-1 block text-[13px] font-medium text-gray-700">
                {t("conditionalFormat.rule")}
              </span>
              <div className="space-y-2">
                <select
                  className="h-[32px] w-full min-w-0 rounded-md border border-gray-300 bg-white px-2 text-[13px] text-gray-800"
                  value={operator}
                  onChange={(event) => setOperator(event.target.value as ConditionalFormatConditionOption)}
                  aria-label={t("conditionalFormat.operator")}
                >
                  <optgroup label={t("conditionalFormat.numberRules")}>
                    {CELL_VALUE_OPERATOR_OPTIONS.map((option) => (
                      <option key={option} value={option}>
                        {getOperatorLabel(option)}
                      </option>
                    ))}
                  </optgroup>
                  <optgroup label={t("conditionalFormat.textRules")}>
                    {TEXT_OPERATOR_OPTIONS.map((option) => (
                      <option key={option} value={option}>
                        {getOperatorLabel(option)}
                      </option>
                    ))}
                  </optgroup>
                  <optgroup label={t("conditionalFormat.blankRules")}>
                    {BLANK_OPERATOR_OPTIONS.map((option) => (
                      <option key={option} value={option}>
                        {getOperatorLabel(option)}
                      </option>
                    ))}
                  </optgroup>
                </select>
                {needsNumericValue ? (
                  <div className={needsSecondThreshold ? "grid grid-cols-2 gap-2" : ""}>
                    <input
                      type="number"
                      className="h-[32px] min-w-0 rounded-md border border-gray-300 px-2 text-[13px] text-gray-800"
                      value={threshold}
                      onChange={(event) => setThreshold(event.target.value)}
                      aria-label={t("conditionalFormat.threshold")}
                    />
                    {needsSecondThreshold ? (
                      <input
                        type="number"
                        className="h-[32px] min-w-0 rounded-md border border-gray-300 px-2 text-[13px] text-gray-800"
                        value={threshold2}
                        onChange={(event) => setThreshold2(event.target.value)}
                        aria-label={t("conditionalFormat.threshold2")}
                      />
                    ) : null}
                  </div>
                ) : null}
                {needsTextValue ? (
                  <input
                    type="text"
                    className="h-[32px] w-full min-w-0 rounded-md border border-gray-300 px-2 text-[13px] text-gray-800"
                    value={textValue}
                    onChange={(event) => setTextValue(event.target.value)}
                    aria-label={t("conditionalFormat.textValue")}
                  />
                ) : null}
              </div>
            </label>
            <div className="grid grid-cols-2 gap-3">
              <label className="block">
                <span className="mb-1 block text-[13px] font-medium text-gray-700">
                  {t("conditionalFormat.fillColor")}
                </span>
                <input
                  type="color"
                  className="h-[32px] w-full rounded-md border border-gray-300 bg-white px-1 py-1"
                  value={fillColor}
                  onChange={(event) => setFillColor(event.target.value)}
                  aria-label={t("conditionalFormat.fillColor")}
                />
              </label>
              <label className="block">
                <span className="mb-1 block text-[13px] font-medium text-gray-700">
                  {t("conditionalFormat.textColor")}
                </span>
                <input
                  type="color"
                  className="h-[32px] w-full rounded-md border border-gray-300 bg-white px-1 py-1"
                  value={textColor}
                  onChange={(event) => setTextColor(event.target.value)}
                  aria-label={t("conditionalFormat.textColor")}
                />
              </label>
            </div>
            <div
              className="rounded-md border border-gray-200 px-3 py-2 text-[13px] font-medium"
              style={{ backgroundColor: fillColor, color: textColor }}
            >
              {t("conditionalFormat.preview")}
            </div>
          </div>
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
