import { useEffect, useMemo, useState } from "react";
import { coordToLabel, labelToCoord } from "../engine/core/cell-address";
import type {
  CellCoord,
  CellFormat,
  CellRange,
  ConditionalFormatRule,
  SelectionRange,
} from "../engine/core/types";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import {
  AddIcon,
  DeleteIcon,
  EditIcon,
  MoveDownIcon,
  MoveUpIcon,
} from "./icons";
import { useUiStrings } from "./ui-i18n";

interface ConditionalFormatPanelProps {
  onClose: () => void;
}

const DEFAULT_FILL_COLOR = "#fce8e6";
const DEFAULT_TEXT_COLOR = "#a50e0e";
const EMPTY_RULES: ConditionalFormatRule[] = [];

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
  const addGreaterThanConditionalFormatRule = useSpreadsheetStore((s) => s.addGreaterThanConditionalFormatRule);
  const updateGreaterThanConditionalFormatRule = useSpreadsheetStore((s) => s.updateGreaterThanConditionalFormatRule);
  const deleteConditionalFormatRule = useSpreadsheetStore((s) => s.deleteConditionalFormatRule);
  const moveConditionalFormatRule = useSpreadsheetStore((s) => s.moveConditionalFormatRule);
  const [threshold, setThreshold] = useState("0");
  const [fillColor, setFillColor] = useState(DEFAULT_FILL_COLOR);
  const [textColor, setTextColor] = useState(DEFAULT_TEXT_COLOR);
  const [rangeText, setRangeText] = useState(() => formatRanges(selectionRanges));
  const [rangeTouched, setRangeTouched] = useState(false);
  const [selectionBaselineText, setSelectionBaselineText] = useState(() => formatRanges(selectionRanges));
  const [selectionTrackingStarted, setSelectionTrackingStarted] = useState(false);
  const [editingRuleId, setEditingRuleId] = useState<string | null>(null);
  const editingRule = editingRuleId
    ? rules.find((rule) => rule.id === editingRuleId)
    : null;
  const selectionRangeText = formatRanges(selectionRanges);
  const parsedRanges = useMemo(
    () => parseRangeText(rangeText, config),
    [config, rangeText],
  );
  const thresholdNumber = Number(threshold);
  const rangeInvalid = parsedRanges === null;
  const canApply = Number.isFinite(thresholdNumber) && !rangeInvalid;
  const formTitle = editingRuleId
    ? t("conditionalFormat.editRule")
    : t("conditionalFormat.newRule");

  useEffect(() => {
    if (rangeTouched) return;

    if (!editingRuleId) {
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
    editingRuleId,
    rangeTouched,
    selectionBaselineText,
    selectionRangeText,
    selectionTrackingStarted,
  ]);

  useEffect(() => {
    if (editingRuleId && !editingRule) {
      setEditingRuleId(null);
    }
  }, [editingRule, editingRuleId]);

  const resetForm = () => {
    setEditingRuleId(null);
    setThreshold("0");
    setRangeText(selectionRangeText);
    setRangeTouched(false);
    setSelectionBaselineText(selectionRangeText);
    setSelectionTrackingStarted(false);
    setFillColor(DEFAULT_FILL_COLOR);
    setTextColor(DEFAULT_TEXT_COLOR);
  };

  const getRuleSummary = (rule: ConditionalFormatRule) => {
    switch (rule.condition.type) {
      case "cellValue":
        return t("conditionalFormat.ruleSummary", {
          value: String(rule.condition.value),
        });
    }
  };

  const beginEdit = (rule: ConditionalFormatRule) => {
    setEditingRuleId(rule.id);
    setRangeText(formatRuleRanges(rule));
    setRangeTouched(false);
    setSelectionBaselineText(selectionRangeText);
    setSelectionTrackingStarted(false);
    switch (rule.condition.type) {
      case "cellValue":
        setThreshold(String(rule.condition.value));
        break;
    }
    setFillColor(rule.format.bgColor ?? DEFAULT_FILL_COLOR);
    setTextColor(rule.format.textColor ?? DEFAULT_TEXT_COLOR);
  };

  const submitRule = (format: Partial<CellFormat>) => {
    if (!canApply || !parsedRanges) return;
    if (editingRuleId) {
      const updated = updateGreaterThanConditionalFormatRule(
        editingRuleId,
        thresholdNumber,
        format,
        parsedRanges,
      );
      if (updated) {
        setEditingRuleId(null);
      }
      return;
    }

    addGreaterThanConditionalFormatRule(thresholdNumber, format, parsedRanges);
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
              onClick={resetForm}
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
            <ol className="space-y-2">
              {rules.map((rule, index) => {
                const summary = getRuleSummary(rule);
                const rangeLabel = t("conditionalFormat.rangeLabel", {
                  range: formatRuleRanges(rule),
                });
                const selected = editingRuleId === rule.id;

                return (
                  <li
                    key={rule.id}
                    className={`rounded-md border px-3 py-2 ${
                      selected ? "border-blue-300 bg-blue-50" : "border-gray-200 bg-white"
                    }`}
                  >
                    <div className="flex items-start gap-3">
                      <div className="min-w-0 flex-1">
                        <div className="truncate text-[13px] font-medium text-gray-900">
                          {summary}
                        </div>
                        <div className="truncate text-[12px] text-gray-500">
                          {rangeLabel}
                        </div>
                      </div>
                      <div className="flex shrink-0 items-center gap-1 pt-0.5">
                        {rule.format.bgColor ? (
                          <span
                            className="h-4 w-4 rounded border border-gray-300"
                            style={{ backgroundColor: rule.format.bgColor }}
                            aria-hidden="true"
                          />
                        ) : null}
                        {rule.format.textColor ? (
                          <span
                            className="text-[13px] font-semibold leading-none"
                            style={{ color: rule.format.textColor }}
                            aria-hidden="true"
                          >
                            A
                          </span>
                        ) : null}
                      </div>
                    </div>
                    <div className="mt-2 flex justify-end gap-1">
                      <button
                        type="button"
                        className="flex h-7 w-7 items-center justify-center rounded-md text-gray-600 hover:bg-gray-100 disabled:cursor-not-allowed disabled:text-gray-300"
                        onClick={() => moveConditionalFormatRule(rule.id, "up")}
                        disabled={index === 0}
                        aria-label={t("conditionalFormat.moveRuleUpAction", { summary })}
                        title={t("conditionalFormat.moveRuleUpAction", { summary })}
                      >
                        <MoveUpIcon />
                      </button>
                      <button
                        type="button"
                        className="flex h-7 w-7 items-center justify-center rounded-md text-gray-600 hover:bg-gray-100 disabled:cursor-not-allowed disabled:text-gray-300"
                        onClick={() => moveConditionalFormatRule(rule.id, "down")}
                        disabled={index === rules.length - 1}
                        aria-label={t("conditionalFormat.moveRuleDownAction", { summary })}
                        title={t("conditionalFormat.moveRuleDownAction", { summary })}
                      >
                        <MoveDownIcon />
                      </button>
                      <button
                        type="button"
                        className="flex h-7 w-7 items-center justify-center rounded-md text-gray-600 hover:bg-gray-100"
                        onClick={() => beginEdit(rule)}
                        aria-label={t("conditionalFormat.editRuleAction", { summary })}
                        title={t("conditionalFormat.editRuleAction", { summary })}
                      >
                        <EditIcon />
                      </button>
                      <button
                        type="button"
                        className="flex h-7 w-7 items-center justify-center rounded-md text-gray-600 hover:bg-gray-100"
                        onClick={() => deleteConditionalFormatRule(rule.id)}
                        aria-label={t("conditionalFormat.deleteRuleAction", { summary })}
                        title={t("conditionalFormat.deleteRuleAction", { summary })}
                      >
                        <DeleteIcon />
                      </button>
                    </div>
                  </li>
                );
              })}
            </ol>
          )}
        </section>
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
            {editingRuleId ? (
              <button
                type="button"
                className="rounded-md px-2 py-1 text-[12px] text-gray-600 hover:bg-gray-100"
                onClick={resetForm}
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
              <div className="flex items-center gap-2">
                <span className="rounded-md border border-gray-200 bg-gray-50 px-2 py-1.5 text-[13px] text-gray-700">
                  {t("conditionalFormat.greaterThan")}
                </span>
                <input
                  type="number"
                  className="h-[32px] min-w-0 flex-1 rounded-md border border-gray-300 px-2 text-[13px] text-gray-800"
                  value={threshold}
                  onChange={(event) => setThreshold(event.target.value)}
                  aria-label={t("conditionalFormat.threshold")}
                />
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
              onClick={onClose}
            >
              {t("conditionalFormat.close")}
            </button>
            <button
              type="submit"
              className="rounded-md bg-blue-600 px-3 py-1.5 text-[13px] font-medium text-white hover:bg-blue-700 disabled:cursor-not-allowed disabled:bg-blue-300"
              disabled={!canApply}
            >
              {editingRuleId ? t("conditionalFormat.saveRule") : t("conditionalFormat.addRule")}
            </button>
          </div>
        </form>
      </div>
    </aside>
  );
}
