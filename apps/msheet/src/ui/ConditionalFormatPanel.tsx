import {
  useEffect,
  useId,
  useLayoutEffect,
  useMemo,
  useRef,
  useState,
  type FocusEvent,
  type ReactNode,
} from "react";
import { coordToLabel, labelToCoord } from "@msheet/engine/core/cell-address";
import { normalizeConditionalFormatFormulaInput } from "@msheet/engine/conditional-formatting";
import {
  canonicalizeFormulaInput,
  getFormulaExpression,
  localizeFormulaInput,
} from "@msheet/engine/formula/input";
import {
  resolveFormulaDialect,
  type FormulaDialectOptions,
} from "@msheet/engine/formula/dialect";
import {
  buildFormulaRangeReferenceLabel,
  buildFormulaReferenceLabel,
  isFormulaReferenceInput,
  normalizeFormulaReferenceSelection,
  startFormulaReferenceEdit,
  type FormulaReferenceEditState,
  type FormulaReferenceLabelContext,
} from "@msheet/engine/formula/reference-editing";
import {
  extractFormulaRefs,
  REF_COLORS,
  type FormulaRef,
} from "@msheet/engine/formula/ref-highlight";
import type {
  CellCoord,
  CellFormat,
  CellRange,
  CellWrapStyle,
  ConditionalFormatCellValueOperator,
  ConditionalFormatColorScaleStop,
  ConditionalFormatCondition,
  ConditionalFormatDataBarStop,
  ConditionalFormatDateOperator,
  ConditionalFormatFormulaOperand,
  ConditionalFormatNumberOperand,
  ConditionalFormatRule,
  ConditionalFormatTextOperator,
  ConditionalFormatTextOperand,
  SelectionRange,
} from "@msheet/engine/core/types";
import {
  MAX_CELL_FONT_SIZE,
  MIN_CELL_FONT_SIZE,
  normalizeCellFontSize,
} from "@msheet/engine/cell-format";
import {
  buildDateSerial,
  formatTemporalInput,
  getSerialDateParts,
} from "@msheet/engine/temporal";
import type { SpreadsheetSettings } from "@msheet/engine/settings";
import { doBoundsIntersect, normalizeBounds } from "@msheet/engine/merge-model";
import { normalizeNamedRangeKey } from "@msheet/engine/named-ranges";
import { engine, useSpreadsheetStore } from "../store/spreadsheet-store";
import {
  AddIcon,
  AlignIcon,
  BoldIcon,
  CheckIcon,
  ChevronDownIcon,
  CopyIcon,
  DeleteIcon,
  FillColorIcon,
  ItalicIcon,
  MoveDownIcon,
  MoveUpIcon,
  StrikethroughIcon,
  TextColorIcon,
  UnderlineIcon,
  VerticalAlignIcon,
  WrapStyleIcon,
} from "./icons";
import { ColorPickerButton } from "./ColorPickerButton";
import { CELL_TEXT_SIZE } from "./cell-text-layout";
import { useUiStrings } from "./ui-i18n";
import {
  formatDisplayFormatPreview,
  getDisplayFormatMenuSections,
  getDisplayFormatPreview,
  getDisplayFormatUiLabel,
  getPreviewCellForDisplayFormat,
} from "./display-format-menu";
import { FONT_FAMILY_OPTIONS } from "./font-family-options";

interface ConditionalFormatPanelProps {
  onClose: () => void;
}

type ConditionalFormatFormMode = "new" | "edit" | null;
type ConditionalFormatRuleScope = "worksheet" | "selection";
type RulePickerGroupId =
  | "special"
  | "visual"
  | "rankedAverage"
  | "number"
  | "text"
  | "date"
  | "formula";
type ConditionalFormatConditionOption =
  | ConditionalFormatCellValueOperator
  | ConditionalFormatDateOperator
  | "textContains"
  | "textDoesNotContain"
  | "textBeginsWith"
  | "textEndsWith"
  | "textEqualTo"
  | "blank"
  | "nonBlank"
  | "error"
  | "nonError"
  | "duplicateValues"
  | "uniqueValues"
  | "colorScale"
  | "dataBar"
  | "topRankedValues"
  | "bottomRankedValues"
  | "aboveAverage"
  | "belowAverage"
  | "atOrAboveAverage"
  | "atOrBelowAverage"
  | "customFormula";

type ConditionalFormatReferenceTarget =
  | "applyRange"
  | "threshold"
  | "threshold2"
  | "textValue"
  | "dateValue"
  | "formulaValue"
  | "minStopValue"
  | "midStopValue"
  | "maxStopValue";

type ColorScaleStopType = ConditionalFormatColorScaleStop["type"];

const DEFAULT_FILL_COLOR = "#fce8e6";
const DEFAULT_TEXT_COLOR = "#a50e0e";
const DEFAULT_COLOR_SCALE_MIN_COLOR = "#f8696b";
const DEFAULT_COLOR_SCALE_MID_COLOR = "#ffeb84";
const DEFAULT_COLOR_SCALE_MAX_COLOR = "#63be7b";
const DEFAULT_DATA_BAR_COLOR = "#4f86f7";
const DEFAULT_DATA_BAR_NEGATIVE_COLOR = "#ea4335";
const DEFAULT_DATA_BAR_AXIS_COLOR = "#6b7280";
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
const ERROR_OPERATOR_OPTIONS: ConditionalFormatConditionOption[] = [
  "error",
  "nonError",
];
const DUPLICATE_OPERATOR_OPTIONS: ConditionalFormatConditionOption[] = [
  "duplicateValues",
  "uniqueValues",
];
const COLOR_SCALE_OPERATOR_OPTIONS: ConditionalFormatConditionOption[] = [
  "colorScale",
];
const DATA_BAR_OPERATOR_OPTIONS: ConditionalFormatConditionOption[] = [
  "dataBar",
];
const MIN_COLOR_SCALE_STOP_OPTIONS: ColorScaleStopType[] = [
  "min",
  "number",
  "percent",
  "percentile",
  "formula",
];
const MID_COLOR_SCALE_STOP_OPTIONS: ColorScaleStopType[] = [
  "mid",
  "number",
  "percent",
  "percentile",
  "formula",
];
const MAX_COLOR_SCALE_STOP_OPTIONS: ColorScaleStopType[] = [
  "max",
  "number",
  "percent",
  "percentile",
  "formula",
];
const RANKED_OPERATOR_OPTIONS: ConditionalFormatConditionOption[] = [
  "topRankedValues",
  "bottomRankedValues",
];
const AVERAGE_OPERATOR_OPTIONS: ConditionalFormatConditionOption[] = [
  "aboveAverage",
  "belowAverage",
  "atOrAboveAverage",
  "atOrBelowAverage",
];
const FORMULA_OPERATOR_OPTIONS: ConditionalFormatConditionOption[] = [
  "customFormula",
];
const DATE_OPERATOR_OPTIONS: ConditionalFormatDateOperator[] = [
  "dateIs",
  "dateBefore",
  "dateOnOrBefore",
  "dateAfter",
  "dateOnOrAfter",
  "today",
  "yesterday",
  "tomorrow",
  "last7Days",
  "lastWeek",
  "thisWeek",
  "nextWeek",
  "lastMonth",
  "thisMonth",
  "nextMonth",
];

function getRulePickerGroupIdForOperator(
  operator: ConditionalFormatConditionOption,
): RulePickerGroupId {
  if (CELL_VALUE_OPERATOR_OPTIONS.includes(operator as ConditionalFormatCellValueOperator)) {
    return "number";
  }
  if (TEXT_OPERATOR_OPTIONS.includes(operator)) return "text";
  if (DATE_OPERATOR_OPTIONS.includes(operator as ConditionalFormatDateOperator)) return "date";
  if (BLANK_OPERATOR_OPTIONS.includes(operator)) return "special";
  if (ERROR_OPERATOR_OPTIONS.includes(operator)) return "special";
  if (DUPLICATE_OPERATOR_OPTIONS.includes(operator)) return "special";
  if (RANKED_OPERATOR_OPTIONS.includes(operator)) return "rankedAverage";
  if (AVERAGE_OPERATOR_OPTIONS.includes(operator)) return "rankedAverage";
  if (COLOR_SCALE_OPERATOR_OPTIONS.includes(operator)) return "visual";
  if (DATA_BAR_OPERATOR_OPTIONS.includes(operator)) return "visual";
  return "formula";
}

const DISPLAY_FORMAT_PICKER_GAP = 4;
const DISPLAY_FORMAT_PICKER_MAX_HEIGHT = 300;
const DISPLAY_FORMAT_PICKER_WIDTH = 284;
const FONT_FAMILY_PICKER_WIDTH = 260;
const FONT_FAMILY_PICKER_MAX_HEIGHT = 320;
const CONDITIONAL_DROPDOWN_MAX_HEIGHT = 280;
const WRAP_PICKER_WIDTH = 180;
const WRAP_PICKER_MAX_HEIGHT = 220;
const REGULAR_RULE_UI_STYLE_KEYS = new Set<string>([
  "bgColor",
  "textColor",
  "bold",
  "italic",
  "underline",
  "strikethrough",
  "fontFamily",
  "fontSize",
  "align",
  "verticalAlign",
  "wrapStyle",
  "displayFormat",
  "displayFormatSource",
]);

function hasPreservedRegularStyleOutput(format: Partial<CellFormat> | undefined): boolean {
  return Object.entries(format ?? {}).some(([key, value]) => (
    value !== undefined && !REGULAR_RULE_UI_STYLE_KEYS.has(key)
  ));
}

function hasExplicitFalseTextStyle(format: Partial<CellFormat> | undefined): boolean {
  return format?.bold === false
    || format?.italic === false
    || format?.underline === false
    || format?.strikethrough === false;
}

function getFontFamilyLabel(
  value: string | undefined,
  t: ReturnType<typeof useUiStrings>["t"],
): string {
  if (!value) return t("toolbar.fontFamily.default");
  return FONT_FAMILY_OPTIONS.find((option) => option.value === value)?.label
    ?? t("toolbar.fontFamily.custom");
}

function toConditionalFontSizeValue(fontSize: number | undefined): number | undefined {
  const normalized = normalizeCellFontSize(fontSize);
  if (normalized === undefined) return undefined;
  return normalized === CELL_TEXT_SIZE ? undefined : normalized;
}

function FormatToolbarButton({
  title,
  active,
  onClick,
  children,
}: {
  title: string;
  active?: boolean;
  onClick: () => void;
  children: ReactNode;
}) {
  return (
    <button
      type="button"
      className={`flex h-[30px] w-[30px] items-center justify-center rounded-md border ${
        active
          ? "border-blue-500 bg-blue-50 text-blue-700"
          : "border-gray-300 bg-white text-gray-700 hover:bg-gray-50"
      }`}
      onClick={onClick}
      aria-label={title}
      aria-pressed={!!active}
      title={title}
    >
      {children}
    </button>
  );
}

function ConditionalDisplayFormatPicker({
  value,
  currencySymbol,
  locale,
  functionLanguage,
  dateOrderPreference,
  decimalSeparator,
  thousandsSeparator,
  onChange,
}: {
  value: string | undefined;
  currencySymbol: string;
  locale: string | undefined;
  functionLanguage: SpreadsheetSettings["functionLanguage"] | undefined;
  dateOrderPreference: SpreadsheetSettings["dateOrderPreference"];
  decimalSeparator: string;
  thousandsSeparator: string;
  onChange: (value: string | undefined) => void;
}) {
  const { t } = useUiStrings();
  const [open, setOpen] = useState(false);
  const [position, setPosition] = useState<{
    top: number;
    left: number;
    width: number;
    maxHeight: number;
  } | null>(null);
  const rootRef = useRef<HTMLDivElement | null>(null);
  const buttonRef = useRef<HTMLButtonElement | null>(null);
  const menuId = useId();
  const currentLabel = getDisplayFormatUiLabel(value, currencySymbol, locale, dateOrderPreference, t);
  const menuSections = useMemo(
    () => getDisplayFormatMenuSections({
      currencySymbol,
      locale,
      dateOrderPreference,
      includeCustom: false,
    }),
    [currencySymbol, dateOrderPreference, locale],
  );

  const updatePosition = () => {
    const button = buttonRef.current;
    if (!button) return;

    const rect = button.getBoundingClientRect();
    const viewportPadding = 8;
    const spaceBelow = window.innerHeight - rect.bottom - DISPLAY_FORMAT_PICKER_GAP - viewportPadding;
    const spaceAbove = rect.top - DISPLAY_FORMAT_PICKER_GAP - viewportPadding;
    const openAbove = spaceAbove > spaceBelow;
    const availableHeight = Math.max(160, openAbove ? spaceAbove : spaceBelow);
    const maxHeight = Math.min(DISPLAY_FORMAT_PICKER_MAX_HEIGHT, availableHeight);
    const left = Math.min(
      window.innerWidth - DISPLAY_FORMAT_PICKER_WIDTH - viewportPadding,
      Math.max(viewportPadding, rect.left),
    );

    setPosition({
      top: openAbove
        ? Math.max(viewportPadding, rect.top - DISPLAY_FORMAT_PICKER_GAP - maxHeight)
        : rect.bottom + DISPLAY_FORMAT_PICKER_GAP,
      left,
      width: DISPLAY_FORMAT_PICKER_WIDTH,
      maxHeight,
    });
  };

  useLayoutEffect(() => {
    if (!open) {
      setPosition(null);
      return undefined;
    }

    updatePosition();
    window.addEventListener("resize", updatePosition);
    window.addEventListener("scroll", updatePosition, true);
    return () => {
      window.removeEventListener("resize", updatePosition);
      window.removeEventListener("scroll", updatePosition, true);
    };
  }, [open]);

  useEffect(() => {
    if (!open) return undefined;

    const handlePointerDown = (event: MouseEvent) => {
      const target = event.target;
      if (target instanceof Node && rootRef.current?.contains(target)) return;
      setOpen(false);
    };
    const handleKeyDown = (event: KeyboardEvent) => {
      if (event.key !== "Escape") return;
      setOpen(false);
      buttonRef.current?.focus();
    };

    document.addEventListener("mousedown", handlePointerDown);
    document.addEventListener("keydown", handleKeyDown);
    return () => {
      document.removeEventListener("mousedown", handlePointerDown);
      document.removeEventListener("keydown", handleKeyDown);
    };
  }, [open]);

  return (
    <div ref={rootRef} className="relative">
      <button
        type="button"
        ref={buttonRef}
        data-testid="conditional-format-display-format-button"
        className={`flex h-[30px] w-[108px] items-center justify-center gap-1 rounded-md border px-1.5 text-[13px] ${
          value
            ? "border-blue-500 bg-blue-50 text-blue-700"
            : "border-gray-300 bg-white text-gray-700 hover:bg-gray-50"
        }`}
        onClick={() => setOpen((next) => !next)}
        title={t("toolbar.numberFormat")}
        aria-label={t("toolbar.numberFormatCurrent", { label: currentLabel })}
        aria-haspopup="menu"
        aria-expanded={open}
        aria-controls={menuId}
      >
        <span className="shrink-0 text-[15px] font-medium leading-none">123</span>
        <span className="min-w-0 truncate">{currentLabel}</span>
        <ChevronDownIcon className={`shrink-0 text-gray-500 ${open ? "rotate-180" : ""}`} />
      </button>
      {open ? (
        <div
          id={menuId}
          role="menu"
          aria-label={t("toolbar.numberFormatOptions")}
          className="fixed z-50 overflow-y-auto rounded-md border border-gray-300 bg-white py-1 shadow-lg"
          style={{
            top: position?.top ?? 0,
            left: position?.left ?? 0,
            width: position?.width ?? DISPLAY_FORMAT_PICKER_WIDTH,
            maxHeight: position?.maxHeight ?? DISPLAY_FORMAT_PICKER_MAX_HEIGHT,
            visibility: position ? "visible" : "hidden",
          }}
        >
          {menuSections.map((section, sectionIndex) => (
            <div
              key={sectionIndex}
              className={sectionIndex > 0 ? "border-t border-gray-200 py-1" : "py-1"}
            >
              {section.map((option) => {
                const selected = option.displayFormat === value || (!option.displayFormat && !value);
                const preview = getDisplayFormatPreview(
                  option,
                  locale,
                  dateOrderPreference,
                  decimalSeparator,
                  thousandsSeparator,
                  functionLanguage,
                );
                return (
                  <button
                    key={`${option.id}-${option.displayFormat ?? "automatic"}`}
                    type="button"
                    role="menuitemradio"
                    aria-checked={selected}
                    className={`relative grid min-h-[30px] w-full grid-cols-[minmax(0,1fr)_auto] items-center gap-2 px-8 py-1 text-left text-[13px] ${
                      selected
                        ? "bg-blue-50 text-blue-700"
                        : "text-gray-800 hover:bg-gray-50"
                    }`}
                    onClick={() => {
                      onChange(option.displayFormat);
                      setOpen(false);
                      window.requestAnimationFrame(() => buttonRef.current?.focus());
                    }}
                  >
                    <span className="absolute left-2 flex h-4 w-4 items-center justify-center">
                      {selected ? <CheckIcon /> : null}
                    </span>
                    <span className="min-w-0 truncate">{t(option.labelKey)}</span>
                    {preview ? (
                      <span className="max-w-[120px] truncate text-[12px] text-gray-500">
                        {preview}
                      </span>
                    ) : null}
                  </button>
                );
              })}
            </div>
          ))}
        </div>
      ) : null}
    </div>
  );
}

function ConditionalFontFamilyPicker({
  value,
  onChange,
}: {
  value: string | undefined;
  onChange: (value: string | undefined) => void;
}) {
  const { t } = useUiStrings();
  const [open, setOpen] = useState(false);
  const [position, setPosition] = useState<{
    top: number;
    left: number;
    width: number;
    maxHeight: number;
  } | null>(null);
  const rootRef = useRef<HTMLDivElement | null>(null);
  const buttonRef = useRef<HTMLButtonElement | null>(null);
  const menuRef = useRef<HTMLDivElement | null>(null);
  const menuId = useId();
  const currentLabel = getFontFamilyLabel(value, t);
  const options = value && !FONT_FAMILY_OPTIONS.some((option) => option.value === value)
    ? [{ label: t("toolbar.fontFamily.custom"), value }, ...FONT_FAMILY_OPTIONS]
    : FONT_FAMILY_OPTIONS;

  const updatePosition = () => {
    const button = buttonRef.current;
    if (!button) return;

    const rect = button.getBoundingClientRect();
    const viewportPadding = 8;
    const spaceBelow = window.innerHeight - rect.bottom - DISPLAY_FORMAT_PICKER_GAP - viewportPadding;
    const spaceAbove = rect.top - DISPLAY_FORMAT_PICKER_GAP - viewportPadding;
    const openAbove = spaceAbove > spaceBelow;
    const availableHeight = Math.max(160, openAbove ? spaceAbove : spaceBelow);
    const maxHeight = Math.min(FONT_FAMILY_PICKER_MAX_HEIGHT, availableHeight);
    const left = Math.min(
      window.innerWidth - FONT_FAMILY_PICKER_WIDTH - viewportPadding,
      Math.max(viewportPadding, rect.left),
    );

    setPosition({
      top: openAbove
        ? Math.max(viewportPadding, rect.top - DISPLAY_FORMAT_PICKER_GAP - maxHeight)
        : rect.bottom + DISPLAY_FORMAT_PICKER_GAP,
      left,
      width: FONT_FAMILY_PICKER_WIDTH,
      maxHeight,
    });
  };

  useLayoutEffect(() => {
    if (!open) {
      setPosition(null);
      return undefined;
    }

    updatePosition();
    window.addEventListener("resize", updatePosition);
    window.addEventListener("scroll", updatePosition, true);
    return () => {
      window.removeEventListener("resize", updatePosition);
      window.removeEventListener("scroll", updatePosition, true);
    };
  }, [open]);

  useEffect(() => {
    if (!open) return undefined;

    window.requestAnimationFrame(() => {
      const selected = menuRef.current?.querySelector<HTMLElement>(
        '[role="menuitemradio"][aria-checked="true"]',
      );
      if (selected && typeof selected.scrollIntoView === "function") {
        selected.scrollIntoView({ block: "nearest" });
      }
    });

    const handlePointerDown = (event: MouseEvent) => {
      const target = event.target;
      if (target instanceof Node && rootRef.current?.contains(target)) return;
      setOpen(false);
    };
    const handleKeyDown = (event: KeyboardEvent) => {
      if (event.key !== "Escape") return;
      setOpen(false);
      buttonRef.current?.focus();
    };

    document.addEventListener("mousedown", handlePointerDown);
    document.addEventListener("keydown", handleKeyDown);
    return () => {
      document.removeEventListener("mousedown", handlePointerDown);
      document.removeEventListener("keydown", handleKeyDown);
    };
  }, [open]);

  return (
    <div ref={rootRef} className="relative">
      <button
        type="button"
        ref={buttonRef}
        data-testid="conditional-format-font-family-button"
        className={`flex h-[30px] w-[100px] items-center justify-center gap-1 rounded-md border px-1.5 text-[13px] ${
          value
            ? "border-blue-500 bg-blue-50 text-blue-700"
            : "border-gray-300 bg-white text-gray-700 hover:bg-gray-50"
        }`}
        onClick={() => setOpen((next) => !next)}
        title={t("toolbar.fontFamily.label")}
        aria-label={t("toolbar.fontFamily.current", { label: currentLabel })}
        aria-haspopup="menu"
        aria-expanded={open}
        aria-controls={menuId}
      >
        <span
          className="min-w-0 truncate"
          style={value ? { fontFamily: value } : undefined}
        >
          {currentLabel}
        </span>
        <ChevronDownIcon className={`shrink-0 text-gray-500 ${open ? "rotate-180" : ""}`} />
      </button>
      {open ? (
        <div
          ref={menuRef}
          id={menuId}
          role="menu"
          aria-label={t("toolbar.fontFamily.options")}
          className="fixed z-50 overflow-y-auto rounded-md border border-gray-300 bg-white py-1 shadow-lg"
          style={{
            top: position?.top ?? 0,
            left: position?.left ?? 0,
            width: position?.width ?? FONT_FAMILY_PICKER_WIDTH,
            maxHeight: position?.maxHeight ?? FONT_FAMILY_PICKER_MAX_HEIGHT,
            visibility: position ? "visible" : "hidden",
          }}
        >
          <button
            type="button"
            role="menuitemradio"
            aria-label={t("toolbar.fontFamily.option", { label: t("toolbar.fontFamily.default") })}
            aria-checked={!value}
            className={`relative flex min-h-[30px] w-full items-center px-8 py-1 text-left text-[13px] ${
              !value
                ? "bg-blue-50 text-blue-700"
                : "text-gray-800 hover:bg-gray-50"
            }`}
            onClick={() => {
              onChange(undefined);
              setOpen(false);
              window.requestAnimationFrame(() => buttonRef.current?.focus());
            }}
          >
            <span className="absolute left-2 flex h-4 w-4 items-center justify-center">
              {!value ? <CheckIcon /> : null}
            </span>
            <span className="min-w-0 truncate">{t("toolbar.fontFamily.default")}</span>
          </button>
          <div className="border-t border-gray-200 py-1">
            {options.map((option) => {
              const selected = option.value === value;
              return (
                <button
                  key={option.value}
                  type="button"
                  role="menuitemradio"
                  aria-label={t("toolbar.fontFamily.option", { label: option.label })}
                  aria-checked={selected}
                  className={`relative flex min-h-[30px] w-full items-center px-8 py-1 text-left text-[13px] ${
                    selected
                      ? "bg-blue-50 text-blue-700"
                      : "text-gray-800 hover:bg-gray-50"
                  }`}
                  onClick={() => {
                    onChange(option.value);
                    setOpen(false);
                    window.requestAnimationFrame(() => buttonRef.current?.focus());
                  }}
                >
                  <span className="absolute left-2 flex h-4 w-4 items-center justify-center">
                    {selected ? <CheckIcon /> : null}
                  </span>
                  <span
                    className="min-w-0 truncate"
                    style={{ fontFamily: option.value }}
                  >
                    {option.label}
                  </span>
                </button>
              );
            })}
          </div>
        </div>
      ) : null}
    </div>
  );
}

function FormatStepButton({
  title,
  disabled,
  onClick,
  children,
}: {
  title: string;
  disabled?: boolean;
  onClick: () => void;
  children: ReactNode;
}) {
  return (
    <button
      type="button"
      className={`flex h-full w-[22px] items-center justify-center text-gray-700 ${
        disabled
          ? "cursor-not-allowed text-gray-300"
          : "hover:bg-gray-50"
      }`}
      disabled={disabled}
      onClick={onClick}
      aria-label={title}
      title={title}
    >
      {children}
    </button>
  );
}

function ConditionalFontSizeControls({
  value,
  onChange,
}: {
  value: number | undefined;
  onChange: (value: number | undefined) => void;
}) {
  const { t } = useUiStrings();
  const displayValue = value ?? CELL_TEXT_SIZE;
  const [draft, setDraft] = useState(String(displayValue));

  useEffect(() => {
    setDraft(String(displayValue));
  }, [displayValue]);

  const commitDraft = () => {
    const normalized = normalizeCellFontSize(Number.parseInt(draft, 10));
    if (normalized === undefined) {
      setDraft(String(displayValue));
      return;
    }
    onChange(toConditionalFontSizeValue(normalized));
  };

  return (
    <div
      className={`flex h-[30px] w-[76px] items-center overflow-hidden rounded-md border bg-white ${
        value
          ? "border-blue-500 text-blue-700"
          : "border-gray-300 text-gray-700"
      }`}
    >
      <FormatStepButton
        title={t("toolbar.fontSize.decrease")}
        disabled={displayValue <= MIN_CELL_FONT_SIZE}
        onClick={() => onChange(toConditionalFontSizeValue(displayValue - 1))}
      >
        <span className="text-[18px] leading-none">-</span>
      </FormatStepButton>
      <input
        aria-label={t("toolbar.fontSize.label")}
        title={t("toolbar.fontSize.label")}
        inputMode="numeric"
        className="h-full w-[30px] border-x border-gray-200 bg-transparent px-0 text-center text-[13px] outline-none transition-colors focus:bg-white focus:ring-1 focus:ring-inset focus:ring-blue-500"
        value={draft}
        onChange={(event) => setDraft(event.target.value.replace(/[^\d]/g, ""))}
        onBlur={commitDraft}
        onKeyDown={(event) => {
          if (event.key === "Enter") {
            commitDraft();
            event.currentTarget.blur();
          } else if (event.key === "Escape") {
            setDraft(String(displayValue));
            event.currentTarget.blur();
          }
        }}
      />
      <FormatStepButton
        title={t("toolbar.fontSize.increase")}
        disabled={displayValue >= MAX_CELL_FONT_SIZE}
        onClick={() => onChange(toConditionalFontSizeValue(displayValue + 1))}
      >
        <span className="text-[18px] leading-none">+</span>
      </FormatStepButton>
    </div>
  );
}

function ConditionalWrapPicker({
  value,
  onChange,
}: {
  value: CellWrapStyle | undefined;
  onChange: (value: CellWrapStyle | undefined) => void;
}) {
  const { t } = useUiStrings();
  const [open, setOpen] = useState(false);
  const [position, setPosition] = useState<{
    top: number;
    left: number;
    width: number;
    maxHeight: number;
  } | null>(null);
  const rootRef = useRef<HTMLDivElement | null>(null);
  const buttonRef = useRef<HTMLButtonElement | null>(null);
  const menuId = useId();
  const iconValue = value ?? "overflow";
  const options: Array<{ value: CellWrapStyle; label: string }> = [
    { value: "overflow", label: t("toolbar.textWrapping.overflow") },
    { value: "wrap", label: t("toolbar.textWrapping.wrap") },
    { value: "clip", label: t("toolbar.textWrapping.clip") },
  ];

  const updatePosition = () => {
    const button = buttonRef.current;
    if (!button) return;

    const rect = button.getBoundingClientRect();
    const viewportPadding = 8;
    const spaceBelow = window.innerHeight - rect.bottom - DISPLAY_FORMAT_PICKER_GAP - viewportPadding;
    const spaceAbove = rect.top - DISPLAY_FORMAT_PICKER_GAP - viewportPadding;
    const openAbove = spaceAbove > spaceBelow;
    const availableHeight = Math.max(120, openAbove ? spaceAbove : spaceBelow);
    const maxHeight = Math.min(WRAP_PICKER_MAX_HEIGHT, availableHeight);
    const left = Math.min(
      window.innerWidth - WRAP_PICKER_WIDTH - viewportPadding,
      Math.max(viewportPadding, rect.left),
    );

    setPosition({
      top: openAbove
        ? Math.max(viewportPadding, rect.top - DISPLAY_FORMAT_PICKER_GAP - maxHeight)
        : rect.bottom + DISPLAY_FORMAT_PICKER_GAP,
      left,
      width: WRAP_PICKER_WIDTH,
      maxHeight,
    });
  };

  useLayoutEffect(() => {
    if (!open) {
      setPosition(null);
      return undefined;
    }

    updatePosition();
    window.addEventListener("resize", updatePosition);
    window.addEventListener("scroll", updatePosition, true);
    return () => {
      window.removeEventListener("resize", updatePosition);
      window.removeEventListener("scroll", updatePosition, true);
    };
  }, [open]);

  useEffect(() => {
    if (!open) return undefined;

    const handlePointerDown = (event: MouseEvent) => {
      const target = event.target;
      if (target instanceof Node && rootRef.current?.contains(target)) return;
      setOpen(false);
    };
    const handleKeyDown = (event: KeyboardEvent) => {
      if (event.key !== "Escape") return;
      setOpen(false);
      buttonRef.current?.focus();
    };

    document.addEventListener("mousedown", handlePointerDown);
    document.addEventListener("keydown", handleKeyDown);
    return () => {
      document.removeEventListener("mousedown", handlePointerDown);
      document.removeEventListener("keydown", handleKeyDown);
    };
  }, [open]);

  return (
    <div ref={rootRef} className="relative">
      <button
        type="button"
        ref={buttonRef}
        className={`flex h-[30px] min-w-[34px] items-center justify-center gap-1 rounded-md border px-2 text-[13px] ${
          value
            ? "border-blue-500 bg-blue-50 text-blue-700"
            : "border-gray-300 bg-white text-gray-700 hover:bg-gray-50"
        }`}
        onClick={() => setOpen((next) => !next)}
        title={t("toolbar.textWrapping.label")}
        aria-label={t("toolbar.textWrapping.label")}
        aria-haspopup="menu"
        aria-expanded={open}
        aria-controls={menuId}
      >
        <WrapStyleIcon value={iconValue} />
        <ChevronDownIcon className={`shrink-0 text-gray-500 ${open ? "rotate-180" : ""}`} />
      </button>
      {open ? (
        <div
          id={menuId}
          role="menu"
          aria-label={t("toolbar.textWrapping.options")}
          className="fixed z-50 overflow-y-auto rounded-md border border-gray-300 bg-white py-1 shadow-lg"
          style={{
            top: position?.top ?? 0,
            left: position?.left ?? 0,
            width: position?.width ?? WRAP_PICKER_WIDTH,
            maxHeight: position?.maxHeight ?? WRAP_PICKER_MAX_HEIGHT,
            visibility: position ? "visible" : "hidden",
          }}
        >
          <button
            type="button"
            role="menuitemradio"
            aria-checked={!value}
            className={`relative flex min-h-[30px] w-full items-center gap-2 px-8 py-1 text-left text-[13px] ${
              !value
                ? "bg-blue-50 text-blue-700"
                : "text-gray-800 hover:bg-gray-50"
            }`}
            onClick={() => {
              onChange(undefined);
              setOpen(false);
              window.requestAnimationFrame(() => buttonRef.current?.focus());
            }}
          >
            <span className="absolute left-2 flex h-4 w-4 items-center justify-center">
              {!value ? <CheckIcon /> : null}
            </span>
            <span className="min-w-0 truncate">{t("toolbar.displayFormat.automatic")}</span>
          </button>
          <div className="border-t border-gray-200 py-1">
            {options.map((option) => {
              const selected = option.value === value;
              return (
                <button
                  key={option.value}
                  type="button"
                  role="menuitemradio"
                  aria-checked={selected}
                  className={`relative flex min-h-[30px] w-full items-center gap-2 px-8 py-1 text-left text-[13px] ${
                    selected
                      ? "bg-blue-50 text-blue-700"
                      : "text-gray-800 hover:bg-gray-50"
                  }`}
                  onClick={() => {
                    onChange(option.value);
                    setOpen(false);
                    window.requestAnimationFrame(() => buttonRef.current?.focus());
                  }}
                >
                  <span className="absolute left-2 flex h-4 w-4 items-center justify-center">
                    {selected ? <CheckIcon /> : null}
                  </span>
                  <span className="shrink-0">
                    <WrapStyleIcon value={option.value} />
                  </span>
                  <span className="min-w-0 truncate">{option.label}</span>
                </button>
              );
            })}
          </div>
        </div>
      ) : null}
    </div>
  );
}

function ConditionalDropdown<T extends string>({
  value,
  options,
  ariaLabel,
  onChange,
  buttonTestId,
  menuTestId,
}: {
  value: T;
  options: Array<{ value: T; label: string }>;
  ariaLabel: string;
  onChange: (value: T) => void;
  buttonTestId?: string;
  menuTestId?: string;
}) {
  const [open, setOpen] = useState(false);
  const [position, setPosition] = useState<{
    top: number;
    left: number;
    width: number;
    maxHeight: number;
  } | null>(null);
  const rootRef = useRef<HTMLDivElement | null>(null);
  const buttonRef = useRef<HTMLButtonElement | null>(null);
  const menuId = useId();
  const currentOption = options.find((option) => option.value === value) ?? options[0];

  const updatePosition = () => {
    const button = buttonRef.current;
    if (!button) return;

    const rect = button.getBoundingClientRect();
    const viewportPadding = 8;
    const spaceBelow = window.innerHeight - rect.bottom - DISPLAY_FORMAT_PICKER_GAP - viewportPadding;
    const spaceAbove = rect.top - DISPLAY_FORMAT_PICKER_GAP - viewportPadding;
    const minimumComfortableHeight = 140;
    const openAbove = spaceBelow < minimumComfortableHeight && spaceAbove > spaceBelow;
    const availableHeight = openAbove ? spaceAbove : spaceBelow;
    const width = rect.width;
    const left = Math.min(
      window.innerWidth - width - viewportPadding,
      Math.max(viewportPadding, rect.left),
    );
    const maxHeight = Math.min(
      CONDITIONAL_DROPDOWN_MAX_HEIGHT,
      Math.max(96, availableHeight),
    );

    setPosition({
      top: openAbove
        ? Math.max(viewportPadding, rect.top - DISPLAY_FORMAT_PICKER_GAP - maxHeight)
        : rect.bottom + DISPLAY_FORMAT_PICKER_GAP,
      left,
      width,
      maxHeight,
    });
  };

  useLayoutEffect(() => {
    if (!open) {
      setPosition(null);
      return undefined;
    }

    updatePosition();
    window.addEventListener("resize", updatePosition);
    window.addEventListener("scroll", updatePosition, true);
    return () => {
      window.removeEventListener("resize", updatePosition);
      window.removeEventListener("scroll", updatePosition, true);
    };
  }, [open, options.length]);

  useEffect(() => {
    if (!open) return undefined;

    const handlePointerDown = (event: MouseEvent) => {
      const target = event.target;
      if (target instanceof Node && rootRef.current?.contains(target)) return;
      setOpen(false);
    };
    const handleKeyDown = (event: KeyboardEvent) => {
      if (event.key !== "Escape") return;
      setOpen(false);
      buttonRef.current?.focus();
    };

    document.addEventListener("mousedown", handlePointerDown);
    document.addEventListener("keydown", handleKeyDown);
    return () => {
      document.removeEventListener("mousedown", handlePointerDown);
      document.removeEventListener("keydown", handleKeyDown);
    };
  }, [open]);

  return (
    <div ref={rootRef} className="relative">
      <button
        type="button"
        ref={buttonRef}
        data-testid={buttonTestId}
        className="flex h-[32px] w-full min-w-0 items-center justify-between rounded-md border border-gray-300 bg-white px-2 text-left text-[13px] text-gray-800 hover:bg-gray-50 focus:outline-none focus:ring-2 focus:ring-blue-500"
        aria-label={ariaLabel}
        aria-haspopup="menu"
        aria-expanded={open}
        aria-controls={menuId}
        onClick={() => setOpen((current) => !current)}
      >
        <span className="min-w-0 truncate">{currentOption?.label ?? ""}</span>
        <ChevronDownIcon className={`shrink-0 text-gray-500 ${open ? "rotate-180" : ""}`} />
      </button>
      {open ? (
        <div
          id={menuId}
          data-testid={menuTestId}
          role="menu"
          aria-label={ariaLabel}
          className="fixed z-50 overflow-y-auto rounded-md border border-gray-300 bg-white py-1 shadow-lg"
          style={{
            top: position?.top ?? 0,
            left: position?.left ?? 0,
            width: position?.width ?? 0,
            maxHeight: position?.maxHeight ?? CONDITIONAL_DROPDOWN_MAX_HEIGHT,
            visibility: position ? "visible" : "hidden",
          }}
        >
          {options.map((option) => {
            const selected = option.value === value;
            return (
              <button
                key={option.value}
                type="button"
                role="menuitemradio"
                aria-checked={selected}
                className={`relative flex min-h-[30px] w-full items-center px-8 py-1 text-left text-[13px] ${
                  selected
                    ? "bg-blue-50 text-blue-700"
                    : "text-gray-800 hover:bg-gray-50"
                }`}
                onClick={() => {
                  onChange(option.value);
                  setOpen(false);
                  window.requestAnimationFrame(() => buttonRef.current?.focus());
                }}
              >
                <span className="absolute left-2 flex h-4 w-4 items-center justify-center">
                  {selected ? <CheckIcon /> : null}
                </span>
                <span className="min-w-0 truncate">{option.label}</span>
              </button>
            );
          })}
        </div>
      ) : null}
    </div>
  );
}

function conditionalFormatRulesIntersectRanges(
  rules: ConditionalFormatRule[],
  ranges: SelectionRange[],
): boolean {
  if (rules.length === 0 || ranges.length === 0) return false;

  const bounds = ranges.map((range) => normalizeBounds(range));
  return rules.some((rule) => (
    rule.ranges.some((range) => {
      const ruleBounds = normalizeBounds(range);
      return bounds.some((selectionBounds) => doBoundsIntersect(ruleBounds, selectionBounds));
    })
  ));
}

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

function isFormulaOperator(operator: ConditionalFormatConditionOption): boolean {
  return FORMULA_OPERATOR_OPTIONS.includes(operator);
}

function isRankedValueOperator(operator: ConditionalFormatConditionOption): boolean {
  return RANKED_OPERATOR_OPTIONS.includes(operator);
}

function isDateOperator(
  operator: ConditionalFormatConditionOption,
): operator is ConditionalFormatDateOperator {
  return DATE_OPERATOR_OPTIONS.includes(operator as ConditionalFormatDateOperator);
}

function isRelativeDateOperator(
  operator: ConditionalFormatDateOperator,
): operator is
  | "today"
  | "yesterday"
  | "tomorrow"
  | "last7Days"
  | "lastWeek"
  | "thisWeek"
  | "nextWeek"
  | "lastMonth"
  | "thisMonth"
  | "nextMonth" {
  return operator === "today"
    || operator === "yesterday"
    || operator === "tomorrow"
    || operator === "last7Days"
    || operator === "lastWeek"
    || operator === "thisWeek"
    || operator === "nextWeek"
    || operator === "lastMonth"
    || operator === "thisMonth"
    || operator === "nextMonth";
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

function formatRanges(
  ranges: Array<Pick<CellRange, "start" | "end">>,
  separator: "," | ";",
): string {
  return ranges.map(formatRange).join(`${separator} `);
}

function formatFormulaReferenceRanges(
  ranges: Array<Pick<CellRange, "start" | "end">>,
  refSheetId: string,
  context: FormulaReferenceLabelContext,
  separator: "," | ";",
): string {
  return ranges.map((range) => (
    range.start.row === range.end.row && range.start.col === range.end.col
      ? buildFormulaReferenceLabel(range.start, refSheetId, context)
      : buildFormulaRangeReferenceLabel(range.start, range.end, refSheetId, context)
  )).join(`${separator} `);
}

function formatRuleRanges(
  rule: ConditionalFormatRule,
  separator: "," | ";",
): string {
  return formatRanges(rule.ranges, separator);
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

function parseRangeText(
  text: string,
  config: { rows: number; cols: number },
  separator: "," | ";",
): SelectionRange[] | null {
  const parts = text.split(separator).map((part) => part.trim());
  if (parts.length === 0 || parts.some((part) => part.length === 0)) return null;

  const ranges: SelectionRange[] = [];
  for (const part of parts) {
    const range = parseRangePart(part, config);
    if (!range) return null;
    ranges.push(range);
  }
  return ranges;
}

function cellsForRange(range: Pick<CellRange, "start" | "end">): CellCoord[] {
  const cells: CellCoord[] = [];
  const startRow = Math.min(range.start.row, range.end.row);
  const endRow = Math.max(range.start.row, range.end.row);
  const startCol = Math.min(range.start.col, range.end.col);
  const endCol = Math.max(range.start.col, range.end.col);

  for (let row = startRow; row <= endRow; row += 1) {
    for (let col = startCol; col <= endCol; col += 1) {
      cells.push({ row, col });
    }
  }

  return cells;
}

function buildRangeHighlightRefs(
  ranges: SelectionRange[] | null,
): FormulaRef[] {
  if (!ranges) return [];

  return ranges.map((range, index) => ({
    start: 0,
    end: 0,
    label: formatRange(range),
    color: REF_COLORS[index % REF_COLORS.length],
    cells: cellsForRange(range),
  }));
}

function padDatePart(value: number): string {
  return String(value).padStart(2, "0");
}

function dateInputValueFromDate(date: Date): string {
  return `${date.getFullYear()}-${padDatePart(date.getMonth() + 1)}-${padDatePart(date.getDate())}`;
}

function dateInputValueFromSerial(serial: number): string {
  const { year, month, day } = getSerialDateParts(serial);
  return `${year}-${padDatePart(month)}-${padDatePart(day)}`;
}

function parseDateInputValue(value: string): number | null {
  const match = value.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!match) return null;

  const year = Number(match[1]);
  const month = Number(match[2]);
  const day = Number(match[3]);
  const serial = buildDateSerial(year, month, day);
  const parts = getSerialDateParts(serial);
  return parts.year === year && parts.month === month && parts.day === day
    ? serial
    : null;
}

function isFormulaOperand(operand: unknown): operand is ConditionalFormatFormulaOperand {
  return (
    typeof operand === "object"
    && operand !== null
    && (operand as { kind?: unknown }).kind === "formula"
    && typeof (operand as { formula?: unknown }).formula === "string"
  );
}

function isFormulaOperandInput(value: string): boolean {
  return isFormulaReferenceInput(value);
}

function normalizeConditionalFormulaInputForUi(
  value: string,
  dialectOptions: FormulaDialectOptions,
): string | null {
  const formula = value.trim();
  if (["", "=", "+"].includes(formula)) return null;

  const canonical = canonicalizeFormulaInput(
    formula.startsWith("=") || formula.startsWith("+") ? formula : `=${formula}`,
    {
      ...dialectOptions,
      functionRegistry: engine.getFormulaFunctionRegistry(),
    },
  );
  return normalizeConditionalFormatFormulaInput(canonical, {
    functionRegistry: engine.getFormulaFunctionRegistry(),
  });
}

function isValidFormulaOperandInput(
  value: string,
  dialectOptions: FormulaDialectOptions,
): boolean {
  return isFormulaOperandInput(value)
    && normalizeConditionalFormulaInputForUi(value, dialectOptions) !== null;
}

function isValidNumberOperandInput(
  value: string,
  dialectOptions: FormulaDialectOptions,
): boolean {
  const trimmed = value.trim();
  if (isFormulaOperandInput(trimmed)) return isValidFormulaOperandInput(trimmed, dialectOptions);
  return trimmed.length > 0 && Number.isFinite(Number(trimmed));
}

function isValidTextOperandInput(
  value: string,
  dialectOptions: FormulaDialectOptions,
): boolean {
  const trimmed = value.trim();
  if (isFormulaOperandInput(trimmed)) return isValidFormulaOperandInput(trimmed, dialectOptions);
  return trimmed.length > 0;
}

function isValidDateOperandInput(
  value: string,
  dialectOptions: FormulaDialectOptions,
): boolean {
  const trimmed = value.trim();
  if (isFormulaOperandInput(trimmed)) return isValidFormulaOperandInput(trimmed, dialectOptions);
  return parseDateInputValue(trimmed) !== null;
}

function isValidRankedValueInput(value: string, mode: "count" | "percent"): boolean {
  const numericValue = Number(value.trim());
  if (!Number.isFinite(numericValue)) return false;
  return mode === "count"
    ? Number.isInteger(numericValue) && numericValue >= 1
    : numericValue > 0 && numericValue <= 100;
}

function shouldShowOperandError(value: string, invalid: boolean): boolean {
  const trimmed = value.trim();
  return invalid && trimmed.length > 0 && trimmed !== "=" && trimmed !== "+";
}

function localizeConditionalFormulaForUi(
  formula: string,
  dialectOptions: FormulaDialectOptions,
): string {
  return localizeFormulaInput(formula, {
    ...dialectOptions,
    functionRegistry: engine.getFormulaFunctionRegistry(),
  });
}

function formatNumberOperandForInput(
  operand: ConditionalFormatNumberOperand,
  dialectOptions: FormulaDialectOptions,
): string {
  return isFormulaOperand(operand)
    ? localizeConditionalFormulaForUi(operand.formula, dialectOptions)
    : String(operand);
}

function formatTextOperandForInput(
  operand: ConditionalFormatTextOperand,
  dialectOptions: FormulaDialectOptions,
): string {
  return isFormulaOperand(operand)
    ? localizeConditionalFormulaForUi(operand.formula, dialectOptions)
    : operand;
}

function formatDateOperandForInput(
  operand: ConditionalFormatNumberOperand,
  dialectOptions: FormulaDialectOptions,
): string {
  return isFormulaOperand(operand)
    ? localizeConditionalFormulaForUi(operand.formula, dialectOptions)
    : dateInputValueFromSerial(operand);
}

function getColorScaleStopType(
  stop: ConditionalFormatColorScaleStop | undefined,
  fallback: Extract<ColorScaleStopType, "min" | "mid" | "max">,
): ColorScaleStopType {
  return stop?.type ?? fallback;
}

function formatColorScaleStopValue(
  stop: ConditionalFormatColorScaleStop | undefined,
  dialectOptions: FormulaDialectOptions,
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
      return String(stop.value);
    case "formula":
      return localizeConditionalFormulaForUi(stop.value.formula, dialectOptions);
  }
}

function colorScaleStopNeedsValue(stopType: ColorScaleStopType): boolean {
  return stopType === "number"
    || stopType === "percent"
    || stopType === "percentile"
    || stopType === "formula";
}

function isValidColorScaleStopInput(
  stopType: ColorScaleStopType,
  value: string,
  dialectOptions: FormulaDialectOptions,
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
      return isValidFormulaOperandInput(trimmed, dialectOptions);
  }
}

export function ConditionalFormatPanel({ onClose }: ConditionalFormatPanelProps) {
  const { t } = useUiStrings();
  const config = useSpreadsheetStore((s) => s.config);
  const locale = useSpreadsheetStore((s) => s.locale);
  const functionLanguage = useSpreadsheetStore((s) => s.functionLanguage);
  const dateOrderPreference = useSpreadsheetStore((s) => s.dateOrderPreference);
  const decimalSeparator = useSpreadsheetStore((s) => s.decimalSeparator);
  const thousandsSeparator = useSpreadsheetStore((s) => s.thousandsSeparator);
  const currencySymbol = useSpreadsheetStore((s) => s.currencySymbol);
  const activeSheetId = useSpreadsheetStore((s) => s.activeSheetId);
  const sheetOrder = useSpreadsheetStore((s) => s.sheetOrder);
  const sheets = useSpreadsheetStore((s) => s.sheets);
  const namedRanges = useSpreadsheetStore((s) => s.namedRanges);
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
  const getCurrentSelectionRanges = () => useSpreadsheetStore.getState().selection.ranges;
  const rangeSeparator = useMemo(
    () => resolveFormulaDialect({ locale, functionLanguage, decimalSeparator }).argumentSeparator,
    [decimalSeparator, functionLanguage, locale],
  );
  const getCurrentSelectionRangeText = () => formatRanges(getCurrentSelectionRanges(), rangeSeparator);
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
    () => parseRangeText(rangeText, config, rangeSeparator),
    [config, rangeSeparator, rangeText],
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
  const regularPreviewDisplay = useMemo(() => {
    if (!displayFormat) {
      return { text: t("conditionalFormat.preview") };
    }

    const previewCell = getPreviewCellForDisplayFormat(
      displayFormat,
      currencySymbol,
      locale,
      dateOrderPreference,
    );
    return formatDisplayFormatPreview(
      previewCell,
      displayFormat,
      locale,
      dateOrderPreference,
      decimalSeparator,
      thousandsSeparator,
      functionLanguage,
    );
  }, [
    currencySymbol,
    dateOrderPreference,
    decimalSeparator,
    displayFormat,
    functionLanguage,
    locale,
    t,
    thousandsSeparator,
  ]);
  const formulaDialectOptions = useMemo(
    () => ({ locale, functionLanguage, decimalSeparator }),
    [decimalSeparator, functionLanguage, locale],
  );
  const rangeInvalid = parsedRanges === null;
  const thresholdInvalid = needsNumericValue
    && !isValidNumberOperandInput(threshold, formulaDialectOptions);
  const threshold2Invalid = needsSecondThreshold
    && !isValidNumberOperandInput(threshold2, formulaDialectOptions);
  const textValueInvalid = needsTextValue
    && !isValidTextOperandInput(textValue, formulaDialectOptions);
  const formulaValueInvalid = needsFormulaValue
    && normalizeConditionalFormulaInputForUi(formulaValue, formulaDialectOptions) === null;
  const dateValueInvalid = needsDateValue
    && !isValidDateOperandInput(dateValue, formulaDialectOptions);
  const rankedValueInvalid = needsRankedValue && !isValidRankedValueInput(rankedValue, rankedMode);
  const minStopInvalid = (needsColorScale || needsDataBar)
    && !isValidColorScaleStopInput(minStopType, minStopValue, formulaDialectOptions);
  const midStopInvalid = needsColorScale
    && colorScaleStops === "3"
    && !isValidColorScaleStopInput(midStopType, midStopValue, formulaDialectOptions);
  const maxStopInvalid = (needsColorScale || needsDataBar)
    && !isValidColorScaleStopInput(maxStopType, maxStopValue, formulaDialectOptions);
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
    const selection = target === "applyRange"
      ? storedSelection
      : normalizeFormulaReferenceSelection(currentValue, storedSelection);
    const edit = startFormulaReferenceEdit({
      value: currentValue,
      label,
      selectionStart: selection.start,
      selectionEnd: selection.end,
      target: referenceAnchor,
      current: referenceCurrent,
      sheetId: referenceSheetId,
      activeState,
      ensureFormulaPrefix: true,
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

  const renderValidationError = (id: string, message: string, invalid: boolean) => (
    invalid ? (
      <span id={id} className="mt-1 block text-[12px] text-red-600">
        {message}
      </span>
    ) : null
  );

  const clearReferenceTarget = () => {
    setActiveReferenceTarget(null);
    selectionCaptureBaselineRef.current = null;
    formulaReferenceEditRef.current = null;
  };

  const buildFormulaHighlightRefs = (input: string): FormulaRef[] => {
    const expression = getFormulaExpression(input);
    if (expression === null) return [];

    return extractFormulaRefs(expression, {
      locale,
      decimalSeparator,
      resolveDefinedName(name) {
        const namedRange = namedRanges[normalizeNamedRangeKey(name)];
        if (!namedRange) return undefined;

        const sheet = sheets[namedRange.sheetId];
        if (!sheet) return undefined;

        return {
          cells: cellsForRange(namedRange),
          sheet: sheet.name,
        };
      },
    });
  };

  const activeInputRefs = useMemo(() => {
    if (!formMode || !activeReferenceTarget) return [];

    if (activeReferenceTarget === "applyRange") {
      return buildRangeHighlightRefs(parsedRanges);
    }

    return buildFormulaHighlightRefs(getReferenceTargetValue(activeReferenceTarget));
  }, [
    activeReferenceTarget,
    activeSheetId,
    dateValue,
    decimalSeparator,
    formMode,
    formulaValue,
    locale,
    maxStopValue,
    midStopValue,
    minStopValue,
    namedRanges,
    parsedRanges,
    rangeText,
    sheetOrder,
    sheets,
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
    return useSpreadsheetStore.subscribe((state, previousState) => {
      if (state.selection.ranges === previousState.selection.ranges) return;
      setRuleScopeSelectionRanges(state.selection.ranges);
    });
  }, [ruleScope]);

  useEffect(() => {
    if (!formMode || !activeReferenceTarget) return undefined;

    return useSpreadsheetStore.subscribe((state, previousState) => {
      const nextRanges = state.selection.ranges;
      if (nextRanges === previousState.selection.ranges) return;
      if (selectionCaptureBaselineRef.current === nextRanges) return;

      selectionCaptureBaselineRef.current = nextRanges;
      const nextRangeText = formatRanges(nextRanges, rangeSeparator);

      if (activeReferenceTarget === "applyRange") {
        setRangeText(nextRangeText);
        return;
      }

      const referenceRange = nextRanges[0];
      if (!referenceRange) return;
      const nextFormulaReferenceText = formatFormulaReferenceRanges(
        nextRanges,
        state.activeSheetId,
        {
          sheets: state.sheets,
          namedRanges: state.namedRanges,
          editingSheetId: activeSheetId,
        },
        rangeSeparator,
      );
      insertReferenceIntoFormulaTarget(
        activeReferenceTarget,
        nextFormulaReferenceText,
        referenceRange.start,
        referenceRange.end,
        state.activeSheetId,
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
    const state = useSpreadsheetStore.getState();
    const currentRules = state.sheets[state.activeSheetId]?.conditionalFormats ?? [];
    setRulesMenuAvailability({
      clearSelected: conditionalFormatRulesIntersectRanges(currentRules, state.selection.ranges),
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
    const inputTarget: Extract<
      ConditionalFormatReferenceTarget,
      "minStopValue" | "midStopValue" | "maxStopValue"
    > = target === "min"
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
              className={referenceInputClass(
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
      ? localizeConditionalFormulaForUi(operand.formula, formulaDialectOptions)
      : String(operand));

  const formatTextOperandForSummary = (operand: ConditionalFormatTextOperand) =>
    (isFormulaOperand(operand)
      ? localizeConditionalFormulaForUi(operand.formula, formulaDialectOptions)
      : operand);

  const formatDateOperandForSummary = (operand: ConditionalFormatNumberOperand) =>
    (isFormulaOperand(operand)
      ? localizeConditionalFormulaForUi(operand.formula, formulaDialectOptions)
      : formatTemporalInput(operand, "date", locale, dateOrderPreference));

  const buildFormulaOperand = (value: string): ConditionalFormatFormulaOperand | null => {
    const formula = normalizeConditionalFormulaInputForUi(value, formulaDialectOptions);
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
          formula: localizeConditionalFormulaForUi(rule.condition.formula, formulaDialectOptions),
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
        const formula = normalizeConditionalFormulaInputForUi(formulaValue, formulaDialectOptions);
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
        setThreshold(formatNumberOperandForInput(rule.condition.value, formulaDialectOptions));
        setTextValue("");
        setFormulaValue("=");
        setDateValue(dateInputValueFromDate(new Date()));
        switch (rule.condition.operator) {
          case "between":
          case "notBetween":
            setThreshold2(formatNumberOperandForInput(rule.condition.value2, formulaDialectOptions));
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
        setTextValue(formatTextOperandForInput(rule.condition.value, formulaDialectOptions));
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
        setMinStopValue(formatColorScaleStopValue(rule.condition.min, formulaDialectOptions));
        setMidStopType(getColorScaleStopType(rule.condition.mid, "mid"));
        setMidStopValue(formatColorScaleStopValue(rule.condition.mid, formulaDialectOptions));
        setMaxStopType(getColorScaleStopType(rule.condition.max, "max"));
        setMaxStopValue(formatColorScaleStopValue(rule.condition.max, formulaDialectOptions));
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
        setMinStopValue(formatColorScaleStopValue(rule.condition.min, formulaDialectOptions));
        setMaxStopType(getColorScaleStopType(rule.condition.max, "max"));
        setMaxStopValue(formatColorScaleStopValue(rule.condition.max, formulaDialectOptions));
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
        setFormulaValue(localizeConditionalFormulaForUi(rule.condition.formula, formulaDialectOptions));
        setDateValue(dateInputValueFromDate(new Date()));
        break;
      case "date":
        setOperator(rule.condition.operator);
        setThreshold("0");
        setThreshold2("0");
        setTextValue("");
        setFormulaValue("=");
        setDateValue("value" in rule.condition
          ? formatDateOperandForInput(rule.condition.value, formulaDialectOptions)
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
        <section className="px-4 py-4">
	          <div className="mb-2 flex items-center justify-between">
	            <h3 className="text-[13px] font-semibold text-gray-800">
	              {t("conditionalFormat.rules")}
	            </h3>
	            <div className="flex items-center gap-1">
              <button
                type="button"
                className="flex h-7 w-7 items-center justify-center rounded-md text-gray-600 hover:bg-gray-100"
                onClick={openNewForm}
                aria-label={t("conditionalFormat.newRule")}
                title={t("conditionalFormat.newRule")}
              >
                <AddIcon />
              </button>
              <div ref={rulesMenuRef} className="relative">
                <button
	                  type="button"
	                  className="flex h-7 w-7 items-center justify-center rounded-md text-gray-600 hover:bg-gray-100 disabled:cursor-not-allowed disabled:text-gray-300"
	                  onClick={toggleRulesMenu}
	                  disabled={allRules.length === 0}
	                  aria-label={t("conditionalFormat.ruleActions")}
	                  title={t("conditionalFormat.ruleActions")}
                  aria-haspopup="menu"
                  aria-expanded={rulesMenuOpen}
                >
                  <ChevronDownIcon className={rulesMenuOpen ? "rotate-180" : ""} />
                </button>
                {rulesMenuOpen ? (
                  <div
                    role="menu"
                    aria-label={t("conditionalFormat.ruleActions")}
                    className="absolute right-0 top-full z-40 mt-1 w-[220px] rounded-md border border-gray-200 bg-white p-1 shadow-lg"
                  >
                    <button
                      type="button"
                      role="menuitem"
                      className="flex w-full items-center rounded px-2 py-1.5 text-left text-[12px] text-gray-700 hover:bg-gray-100 disabled:cursor-not-allowed disabled:text-gray-300 disabled:hover:bg-transparent"
                      disabled={!rulesMenuAvailability.clearSelected}
                      onClick={handleClearSelectedRules}
                    >
                      {t("conditionalFormat.clearSelectedRules")}
                    </button>
                    <button
                      type="button"
                      role="menuitem"
                      className="flex w-full items-center rounded px-2 py-1.5 text-left text-[12px] text-red-700 hover:bg-red-50 disabled:cursor-not-allowed disabled:text-gray-300 disabled:hover:bg-transparent"
                      disabled={!rulesMenuAvailability.clearAll}
                      onClick={handleClearAllRules}
                    >
                      {t("conditionalFormat.clearAllRules")}
                    </button>
                  </div>
                ) : null}
	              </div>
	            </div>
	          </div>
	          <select
	            className="mb-3 h-8 w-full rounded-md border border-gray-300 bg-white px-2 text-[13px] text-gray-800"
	            value={ruleScope}
	            onChange={(event) => {
	              const nextScope = event.target.value === "selection" ? "selection" : "worksheet";
	              if (nextScope === "selection") {
	                setRuleScopeSelectionRanges(getCurrentSelectionRanges());
	              }
	              setRuleScope(nextScope);
	              setRulesMenuOpen(false);
	            }}
	            aria-label={t("conditionalFormat.ruleScope")}
	          >
	            <option value="selection">{t("conditionalFormat.ruleScopeSelection")}</option>
	            <option value="worksheet">{t("conditionalFormat.ruleScopeWorksheet")}</option>
	          </select>
	          {visibleRules.length === 0 ? (
	            <div className="rounded-md border border-dashed border-gray-300 px-3 py-5 text-center text-[13px] text-gray-500">
	              {allRules.length === 0
	                ? t("conditionalFormat.noRules")
	                : t("conditionalFormat.noRulesForSelection")}
	            </div>
	          ) : (
	            <ol className="space-y-1.5">
	              {visibleRules.map((rule) => {
	                const summary = getRuleSummary(rule);
	                const rangeLabel = t("conditionalFormat.rangeLabel", {
	                  range: formatRuleRanges(rule, rangeSeparator),
	                });
	                const ruleIndex = allRules.findIndex((candidate) => candidate.id === rule.id);
	                const selected = formMode === "edit" && editingRuleId === rule.id;
                const textPreviewDecoration = [
                  rule.format.underline ? "underline" : "",
                  rule.format.strikethrough ? "line-through" : "",
                ].filter(Boolean).join(" ") || undefined;
                const hasTextPreview = rule.format.textColor
                  || rule.format.bold
                  || rule.format.italic
                  || rule.format.underline
                  || rule.format.strikethrough;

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
                            {rule.condition.type === "colorScale" ? (
                              <span
                                className="h-3.5 w-8 rounded border border-gray-300"
                                style={{
                                  background: rule.condition.midColor
                                    ? `linear-gradient(90deg, ${rule.condition.minColor}, ${rule.condition.midColor}, ${rule.condition.maxColor})`
                                    : `linear-gradient(90deg, ${rule.condition.minColor}, ${rule.condition.maxColor})`,
                                }}
                                aria-hidden="true"
                              />
                            ) : rule.condition.type === "dataBar" ? (
                              <span
                                className="relative h-3.5 w-8 overflow-hidden rounded border border-gray-300 bg-white"
                                aria-hidden="true"
                              >
                                <span
                                  className="absolute left-0 top-0 h-full w-2.5"
                                  style={{
                                    backgroundColor: rule.condition.negativeColor ?? DEFAULT_DATA_BAR_NEGATIVE_COLOR,
                                  }}
                                />
                                <span
                                  className="absolute left-1/2 top-0 h-full w-px"
                                  style={{
                                    backgroundColor: rule.condition.axisColor ?? DEFAULT_DATA_BAR_AXIS_COLOR,
                                  }}
                                />
                                <span
                                  className="absolute left-1/2 top-0 h-full w-3.5"
                                  style={{ backgroundColor: rule.condition.color }}
                                />
                              </span>
                            ) : rule.format.bgColor ? (
                              <span
                                className="h-3.5 w-3.5 rounded border border-gray-300"
                                style={{ backgroundColor: rule.format.bgColor }}
                                aria-hidden="true"
                              />
                            ) : null}
                            {hasTextPreview ? (
                              <span
                                className="text-[12px] leading-none"
                                style={{
                                  color: rule.format.textColor ?? "#374151",
                                  fontWeight: rule.format.bold ? 700 : 500,
                                  fontStyle: rule.format.italic ? "italic" : undefined,
                                  textDecorationLine: textPreviewDecoration,
                                }}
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
	                          disabled={ruleIndex <= 0}
                          aria-label={t("conditionalFormat.moveRuleUpAction", { summary })}
                          title={t("conditionalFormat.moveRuleUpAction", { summary })}
                        >
                          <MoveUpIcon />
                        </button>
                        <button
	                          type="button"
	                          className="flex h-6 w-6 items-center justify-center rounded-md text-gray-600 hover:bg-gray-100 disabled:cursor-not-allowed disabled:text-gray-300"
	                          onClick={() => moveConditionalFormatRule(rule.id, "down")}
	                          disabled={ruleIndex < 0 || ruleIndex === allRules.length - 1}
                          aria-label={t("conditionalFormat.moveRuleDownAction", { summary })}
                          title={t("conditionalFormat.moveRuleDownAction", { summary })}
                        >
                          <MoveDownIcon />
                        </button>
                        <button
                          type="button"
                          className="flex h-6 w-6 items-center justify-center rounded-md text-gray-600 hover:bg-gray-100"
                          onClick={() => duplicateConditionalFormatRule(rule.id)}
                          aria-label={t("conditionalFormat.duplicateRuleAction", { summary })}
                          title={t("conditionalFormat.duplicateRuleAction", { summary })}
                        >
                          <CopyIcon />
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
          <div className="space-y-3">
            <div className="space-y-3 rounded-md border border-slate-200 bg-slate-50/70 px-3 py-3 shadow-[inset_3px_0_0_rgba(100,116,139,0.28)]">
              <label className="block">
              <span className="mb-1 block text-[13px] font-medium text-gray-700">
                {t("conditionalFormat.applyToRange")}
              </span>
              <input
                type="text"
                ref={registerReferenceInput("applyRange")}
                className={referenceInputClass(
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
                  value={selectedRulePickerGroup.id}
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
                        className={referenceInputClass(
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
                          className={referenceInputClass(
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
                      className={referenceInputClass(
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
                      className={referenceInputClass(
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
                      className={referenceInputClass(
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
                        onRememberCustomColor={rememberCustomColor}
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
                        onRememberCustomColor={rememberCustomColor}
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
                    color: textColor ?? regularPreviewDisplay.color ?? "#111827",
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
                  {regularPreviewDisplay.text}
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
