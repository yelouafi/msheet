import {
  useEffect,
  useId,
  useMemo,
  useRef,
  useState,
  type Dispatch,
  type RefObject,
  type SetStateAction,
} from "react";
import type { BorderLineStyle, CellData, CellWrapStyle } from "../engine/core/types";
import type { SpreadsheetPasteSpecialMode } from "../engine/SpreadsheetEngine";
import {
  MAX_CELL_FONT_SIZE,
  MIN_CELL_FONT_SIZE,
  normalizeCellFontSize,
} from "../engine/cell-format";
import { normalizeDocumentColor } from "../engine/document-colors";
import {
  buildCurrencyDisplayFormat,
  DISPLAY_FORMAT_DATE,
  DISPLAY_FORMAT_DATE_TIME,
  DISPLAY_FORMAT_DURATION,
  DISPLAY_FORMAT_NUMBER,
  DISPLAY_FORMAT_PERCENT,
  DISPLAY_FORMAT_PLAIN_TEXT,
  DISPLAY_FORMAT_SCIENTIFIC,
  DISPLAY_FORMAT_TIME,
  getCurrencyDisplayPreview,
  getDisplayFormatLabel,
  stepDisplayFormatFractionDigits,
} from "../engine/display-format";
import { numberBackend, resolveNumericSeparators } from "../engine/numeric";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import { cellKey, coordToLabel } from "../engine/core/cell-address";
import { getSelectionBounds } from "../engine/selection/selection-model";
import {
  canMergeBounds,
  doBoundsIntersect,
  normalizeBounds,
  type MergeSelectionMode,
} from "../engine/merge-model";
import { resolveFormulaLocale } from "../engine/formula/formula-locale";
import { resolveTemporalLocale } from "../engine/temporal";
import {
  BORDER_STROKE_OPTIONS,
  BORDER_PRESET_OPTIONS,
  DEFAULT_BORDER_COLOR,
  DEFAULT_BORDER_WIDTH,
  hasBorderEdgesInBounds,
  type BorderPreset,
} from "../engine/formatting";
import type { SpreadsheetSettings } from "../engine/settings";
import type { DisplayLanguageSetting } from "./display-language";
import { resolveDisplayLanguage } from "./display-language";
import { formatCellDisplay } from "./cell-display";
import { CELL_TEXT_SIZE } from "./cell-text-layout";
import { getResolvedUiLanguageLabel, getResolvedUiLanguageName, getUiMessage, useUiStrings } from "./ui-i18n";

function useActiveCellFormat() {
  return useSpreadsheetStore((s) => {
    const sheet = s.sheets[s.activeSheetId];
    const cell = sheet?.cells[cellKey(s.selection.activeCell.row, s.selection.activeCell.col)];
    return cell?.format;
  });
}

const DEFAULT_CUSTOM_FORMAT_PREVIEW_CELL: CellData = {
  input: "1234.56",
  value: numberBackend.fromNumber(1234.56),
};

const FONT_FAMILY_OPTIONS: Array<{ label: string; value: string }> = [
  { label: "Arial", value: "Arial, Helvetica, sans-serif" },
  { label: "Amatic SC", value: "\"Amatic SC\", cursive" },
  { label: "Caveat", value: "Caveat, cursive" },
  { label: "Comfortaa", value: "Comfortaa, sans-serif" },
  { label: "Comic Sans MS", value: "\"Comic Sans MS\", cursive" },
  { label: "Courier New", value: "Courier New, Courier, monospace" },
  { label: "EB Garamond", value: "\"EB Garamond\", serif" },
  { label: "Georgia", value: "Georgia, serif" },
  { label: "Helvetica", value: "Helvetica, Arial, sans-serif" },
  { label: "Impact", value: "Impact, Haettenschweiler, 'Arial Narrow Bold', sans-serif" },
  { label: "Lexend", value: "Lexend, sans-serif" },
  { label: "Lora", value: "Lora, serif" },
  { label: "Merriweather", value: "Merriweather, serif" },
  { label: "Montserrat", value: "Montserrat, sans-serif" },
  { label: "Nunito", value: "Nunito, sans-serif" },
  { label: "Open Sans", value: "\"Open Sans\", sans-serif" },
  { label: "Oswald", value: "Oswald, sans-serif" },
  { label: "Pacifico", value: "Pacifico, cursive" },
  { label: "Playfair Display", value: "\"Playfair Display\", serif" },
  { label: "Roboto", value: "Roboto, sans-serif" },
  { label: "Roboto Mono", value: "\"Roboto Mono\", monospace" },
  { label: "Roboto Serif", value: "\"Roboto Serif\", serif" },
  { label: "Spectral", value: "Spectral, serif" },
  { label: "Trebuchet MS", value: "Trebuchet MS, sans-serif" },
  { label: "Times New Roman", value: "Times New Roman, Times, serif" },
  { label: "Verdana", value: "Verdana, Geneva, sans-serif" },
];

const COLOR_PRESET_ROWS: string[][] = [
  ["#ffffff", "#d7e3fc", "#fce8e6", "#feefe3", "#fff4c2", "#d7f4df", "#d7f0f8", "#e7e3fd", "#fce7f3"],
  ["#d0d4dc", "#a8c7fa", "#f6aea9", "#fbc28b", "#fdd663", "#a8e6c3", "#9adbe8", "#c5b8ff", "#f6b8da"],
  ["#9aa0ac", "#669df6", "#f28b82", "#ff8a50", "#fbbc04", "#34a853", "#46bdc6", "#9c7cf7", "#e84298"],
  ["#5f6368", "#4285f4", "#ea4335", "#ff6d01", "#d69200", "#0f9d58", "#0097a7", "#7e57c2", "#c2185b"],
  ["#000000", "#174ea6", "#a50e0e", "#b23c17", "#8d6600", "#0b8043", "#006c7a", "#5b2ab9", "#8e2457"],
];

const COLOR_PRESETS = COLOR_PRESET_ROWS.flat();
const COLOR_PRESET_SET = new Set(COLOR_PRESETS);
const COLOR_MENU_WIDTH = 300;
const COLOR_MENU_VIEWPORT_PADDING = 8;

function useDismissibleMenu<T extends HTMLElement>(
  open: boolean,
  rootRef: RefObject<T | null>,
  setOpen: Dispatch<SetStateAction<boolean>>,
) {
  useEffect(() => {
    if (!open) return;

    const handlePointerDown = (event: PointerEvent) => {
      if (rootRef.current?.contains(event.target as Node)) return;
      setOpen(false);
    };
    const handleKeyDown = (event: KeyboardEvent) => {
      if (event.key === "Escape") setOpen(false);
    };

    document.addEventListener("pointerdown", handlePointerDown);
    document.addEventListener("keydown", handleKeyDown);
    return () => {
      document.removeEventListener("pointerdown", handlePointerDown);
      document.removeEventListener("keydown", handleKeyDown);
    };
  }, [open, rootRef, setOpen]);
}

export function Toolbar() {
  const editingCell = useSpreadsheetStore((s) => s.editingCell);
  const clipboard = useSpreadsheetStore((s) => s.clipboard);
  const clipboardMode = useSpreadsheetStore((s) => s.clipboardMode);
  const copy = useSpreadsheetStore((s) => s.copy);
  const cut = useSpreadsheetStore((s) => s.cut);
  const paste = useSpreadsheetStore((s) => s.paste);
  const pasteText = useSpreadsheetStore((s) => s.pasteText);
  const pasteSpecial = useSpreadsheetStore((s) => s.pasteSpecial);
  const copySelectionAsTSV = useSpreadsheetStore((s) => s.copySelectionAsTSV);
  const clearSelectedFormatting = useSpreadsheetStore((s) => s.clearSelectedFormatting);
  const formatSelectedCells = useSpreadsheetStore((s) => s.formatSelectedCells);
  const nextBorderColor = useSpreadsheetStore((s) => s.nextBorderColor);
  const nextBorderWidth = useSpreadsheetStore((s) => s.nextBorderWidth);
  const nextBorderLineStyle = useSpreadsheetStore((s) => s.nextBorderLineStyle);
  const setNextBorderColor = useSpreadsheetStore((s) => s.setNextBorderColor);
  const setNextBorderWidth = useSpreadsheetStore((s) => s.setNextBorderWidth);
  const setNextBorderLineStyle = useSpreadsheetStore((s) => s.setNextBorderLineStyle);
  const applyBorderPreset = useSpreadsheetStore((s) => s.applyBorderPreset);
  const mergeSelectedCells = useSpreadsheetStore((s) => s.mergeSelectedCells);
  const mergeSelectedCellsHorizontally = useSpreadsheetStore((s) => s.mergeSelectedCellsHorizontally);
  const mergeSelectedCellsVertically = useSpreadsheetStore((s) => s.mergeSelectedCellsVertically);
  const splitSelectedCells = useSpreadsheetStore((s) => s.splitSelectedCells);
  const undo = useSpreadsheetStore((s) => s.undo);
  const redo = useSpreadsheetStore((s) => s.redo);
  const dateOrderPreference = useSpreadsheetStore((s) => s.dateOrderPreference);
  const decimalSeparator = useSpreadsheetStore((s) => s.decimalSeparator);
  const thousandsSeparator = useSpreadsheetStore((s) => s.thousandsSeparator);
  const currencySymbol = useSpreadsheetStore((s) => s.currencySymbol);
  const locale = useSpreadsheetStore((s) => s.locale);
  const functionLanguage = useSpreadsheetStore((s) => s.functionLanguage);
  const displayLanguage = useSpreadsheetStore((s) => s.displayLanguage);
  const activeCell = useSpreadsheetStore((s) => s.selection.activeCell);
  const activeCellInput = useSpreadsheetStore((s) => {
    const sheet = s.sheets[s.activeSheetId];
    return sheet?.cells[cellKey(s.selection.activeCell.row, s.selection.activeCell.col)]?.input ?? "";
  });
  const activeCellValue = useSpreadsheetStore((s) => {
    const sheet = s.sheets[s.activeSheetId];
    return sheet?.cells[cellKey(s.selection.activeCell.row, s.selection.activeCell.col)]?.value ?? null;
  });
  const setSettings = useSpreadsheetStore((s) => s.setSettings);
  const setDisplayLanguage = useSpreadsheetStore((s) => s.setDisplayLanguage);
  const customColors = useSpreadsheetStore((s) => s.customColors);
  const rememberCustomColor = useSpreadsheetStore((s) => s.rememberCustomColor);
  const { t } = useUiStrings();
  const fmt = useActiveCellFormat();
  const [settingsOpen, setSettingsOpen] = useState(false);
  const activeCellData = useMemo<CellData | undefined>(() => {
    if (activeCellInput === "" && activeCellValue === null && !fmt) {
      return undefined;
    }

    return {
      input: activeCellInput,
      value: activeCellValue,
      ...(fmt ? { format: fmt } : {}),
    };
  }, [activeCellInput, activeCellValue, fmt]);
  const settings: SpreadsheetSettings = {
    locale,
    functionLanguage,
    dateOrderPreference,
    decimalSeparator,
    thousandsSeparator,
    currencySymbol,
  };
  const currentDisplayFormat = fmt?.displayFormat;
  const currentFontFamily = fmt?.fontFamily;
  const currentFontSize = fmt?.fontSize ?? CELL_TEXT_SIZE;
  const currentWrapStyle = fmt?.wrapStyle ?? "overflow";
  const hasSingleSelectionRange = useSpreadsheetStore((s) => s.selection.ranges.length === 1);
  const canMergeAll = useSpreadsheetStore((s) => {
    if (s.selection.ranges.length !== 1) {
      return false;
    }

    const sheet = s.sheets[s.activeSheetId];
    const bounds = normalizeBounds(getSelectionBounds(s.selection));
    const result = canMergeBounds(sheet, bounds, "all");
    return result.ok && result.changed !== false;
  });
  const canMergeHorizontally = useSpreadsheetStore((s) => {
    if (s.selection.ranges.length !== 1) {
      return false;
    }

    const sheet = s.sheets[s.activeSheetId];
    const bounds = normalizeBounds(getSelectionBounds(s.selection));
    const result = canMergeBounds(sheet, bounds, "horizontal");
    return result.ok && result.changed !== false;
  });
  const canMergeVertically = useSpreadsheetStore((s) => {
    if (s.selection.ranges.length !== 1) {
      return false;
    }

    const sheet = s.sheets[s.activeSheetId];
    const bounds = normalizeBounds(getSelectionBounds(s.selection));
    const result = canMergeBounds(sheet, bounds, "vertical");
    return result.ok && result.changed !== false;
  });
  const hasMerge = useSpreadsheetStore((s) => {
    if (s.selection.ranges.length !== 1) return false;
    const sheet = s.sheets[s.activeSheetId];
    if (!sheet) return false;
    const bounds = normalizeBounds(getSelectionBounds(s.selection));
    return Object.values(sheet.merges ?? {}).some((region) =>
      doBoundsIntersect(bounds, normalizeBounds(region)),
    );
  });
  const hasSelectionBorders = useSpreadsheetStore((s) => {
    const sheet = s.sheets[s.activeSheetId];
    if (!sheet) return false;
    return hasBorderEdgesInBounds(
      sheet.borderEdges,
      normalizeBounds(getSelectionBounds(s.selection)),
    );
  });
  const hasClipboard = !!clipboard && !!clipboardMode;

  const writeSelectionToClipboard = () => {
    const text = copySelectionAsTSV();
    if (typeof navigator === "undefined" || !navigator.clipboard?.writeText) return;
    void navigator.clipboard.writeText(text).catch(() => {});
  };

  const handleCopyCommand = () => {
    copy();
    writeSelectionToClipboard();
  };

  const handleCutCommand = () => {
    cut();
    writeSelectionToClipboard();
  };

  const handlePasteCommand = () => {
    if (hasClipboard) {
      paste();
      return;
    }
    if (typeof navigator === "undefined" || !navigator.clipboard?.readText) return;
    void navigator.clipboard.readText()
      .then((text) => {
        if (text !== "") {
          pasteText(text);
        }
      })
      .catch(() => {});
  };

  return (
    <div className="flex items-center h-[34px] border-b border-gray-300 bg-gray-50 px-2 gap-1">
      <ToolButton title={`${t("toolbar.undo")} (Ctrl+Z)`} onClick={undo}>&#x21B6;</ToolButton>
      <ToolButton title={`${t("toolbar.redo")} (Ctrl+Shift+Z)`} onClick={redo}>&#x21B7;</ToolButton>
      <Separator />

      <ToolButton title={t("toolbar.copy")} onClick={handleCopyCommand} disabled={!!editingCell}>
        {t("toolbar.copy")}
      </ToolButton>
      <ToolButton title={t("toolbar.cut")} onClick={handleCutCommand} disabled={!!editingCell}>
        {t("toolbar.cut")}
      </ToolButton>
      <PasteSpecialPicker
        disabled={!!editingCell}
        canPasteSpecial={hasClipboard}
        onPaste={handlePasteCommand}
        onPasteSpecial={pasteSpecial}
      />
      <Separator />

      <DisplayFormatControls
        currencySymbol={currencySymbol}
        locale={locale}
        functionLanguage={functionLanguage}
        dateOrderPreference={dateOrderPreference}
        decimalSeparator={decimalSeparator}
        thousandsSeparator={thousandsSeparator}
        previewCell={activeCellData}
        previewCellLabel={coordToLabel(activeCell)}
        value={currentDisplayFormat}
        onChange={(displayFormat) => formatSelectedCells({ displayFormat })}
      />
      <FontFamilyPicker
        value={currentFontFamily}
        onChange={(fontFamily) => formatSelectedCells({ fontFamily })}
      />
      <FontSizeControls
        value={currentFontSize}
        onChange={(fontSize) => formatSelectedCells({ fontSize })}
      />
      <Separator />

      <ToolButton title="Bold (Ctrl+B)" active={!!fmt?.bold} onClick={() => formatSelectedCells({ bold: !fmt?.bold })}>
        <b>B</b>
      </ToolButton>
      <ToolButton title="Italic (Ctrl+I)" active={!!fmt?.italic} onClick={() => formatSelectedCells({ italic: !fmt?.italic })}>
        <i>I</i>
      </ToolButton>
      <ToolButton title="Underline (Ctrl+U)" active={!!fmt?.underline} onClick={() => formatSelectedCells({ underline: !fmt?.underline })}>
        <span style={{ textDecorationLine: "underline" }}>U</span>
      </ToolButton>
      <ToolButton title="Strikethrough" active={!!fmt?.strikethrough} onClick={() => formatSelectedCells({ strikethrough: !fmt?.strikethrough })}>
        <span style={{ textDecorationLine: "line-through" }}>S</span>
      </ToolButton>
      <Separator />

      <ToolButton title="Align Left" active={fmt?.align === "left"} onClick={() => formatSelectedCells({ align: "left" })}>
        <AlignIcon type="left" />
      </ToolButton>
      <ToolButton title="Align Center" active={fmt?.align === "center"} onClick={() => formatSelectedCells({ align: "center" })}>
        <AlignIcon type="center" />
      </ToolButton>
      <ToolButton title="Align Right" active={fmt?.align === "right"} onClick={() => formatSelectedCells({ align: "right" })}>
        <AlignIcon type="right" />
      </ToolButton>
      <Separator />
      <ToolButton title="Align Top" active={fmt?.verticalAlign === "top"} onClick={() => formatSelectedCells({ verticalAlign: "top" })}>
        <VerticalAlignIcon type="top" />
      </ToolButton>
      <ToolButton title="Align Middle" active={fmt?.verticalAlign === "middle"} onClick={() => formatSelectedCells({ verticalAlign: "middle" })}>
        <VerticalAlignIcon type="middle" />
      </ToolButton>
      <ToolButton title="Align Bottom" active={fmt?.verticalAlign === "bottom"} onClick={() => formatSelectedCells({ verticalAlign: "bottom" })}>
        <VerticalAlignIcon type="bottom" />
      </ToolButton>
      <Separator />
      <WrapPicker
        value={currentWrapStyle}
        onChange={(wrapStyle) => formatSelectedCells({ wrapStyle })}
      />
      <BorderPicker
        active={hasSelectionBorders}
        color={nextBorderColor}
        width={nextBorderWidth}
        lineStyle={nextBorderLineStyle}
        onColorChange={setNextBorderColor}
        onWidthChange={setNextBorderWidth}
        onLineStyleChange={setNextBorderLineStyle}
        onApply={applyBorderPreset}
      />
      <Separator />

      <MergePicker
        hasMerge={hasMerge}
        hasSingleSelectionRange={hasSingleSelectionRange}
        canMergeAll={canMergeAll}
        canMergeHorizontally={canMergeHorizontally}
        canMergeVertically={canMergeVertically}
        onMergeAll={mergeSelectedCells}
        onMergeHorizontally={mergeSelectedCellsHorizontally}
        onMergeVertically={mergeSelectedCellsVertically}
        onSplit={splitSelectedCells}
      />
      <Separator />

      <ColorPickerButton
        title="Text color"
        menuLabel="Text color options"
        swatchLabel="text color"
        moreColorsInputTestId="text-color-more-input"
        color={fmt?.textColor}
        defaultColor="#000000"
        customColors={customColors}
        icon={<TextColorIcon color={fmt?.textColor} />}
        onChange={(textColor) => formatSelectedCells({ textColor })}
        onRememberCustomColor={rememberCustomColor}
      />
      <ColorPickerButton
        title="Background color"
        menuLabel="Background color options"
        swatchLabel="background color"
        moreColorsInputTestId="background-color-more-input"
        color={fmt?.bgColor}
        defaultColor="#ffffff"
        customColors={customColors}
        icon={<FillColorIcon color={fmt?.bgColor} />}
        onChange={(bgColor) => formatSelectedCells({ bgColor })}
        onRememberCustomColor={rememberCustomColor}
      />
      <ToolButton title={t("toolbar.clearFormatting")} onClick={clearSelectedFormatting}>
        <ClearFormattingIcon />
      </ToolButton>
      <Separator />
      <ToolButton title={t("toolbar.settings")} onClick={() => setSettingsOpen(true)}>
        <GearIcon />
      </ToolButton>
      {settingsOpen ? (
        <SettingsModal
          initialSettings={settings}
          initialDisplayLanguage={displayLanguage}
          onCancel={() => setSettingsOpen(false)}
          onSave={(nextSettings, nextDisplayLanguage) => {
            setSettings(nextSettings);
            setDisplayLanguage(nextDisplayLanguage);
            setSettingsOpen(false);
          }}
        />
      ) : null}
    </div>
  );
}

function ToolButton({
  children,
  onClick,
  title,
  active,
  disabled,
  className,
}: {
  children: React.ReactNode;
  onClick: () => void;
  title: string;
  active?: boolean;
  disabled?: boolean;
  className?: string;
}) {
  return (
    <button
      type="button"
      className={`px-2 py-1 text-[13px] rounded min-w-[28px] h-[26px] flex items-center justify-center ${
        disabled
          ? "text-gray-400 cursor-not-allowed"
          : "hover:bg-gray-200 active:bg-gray-300"
      } ${active ? "bg-gray-200" : ""} ${className ?? ""}`}
      onClick={onClick}
      title={title}
      aria-label={title}
      disabled={disabled}
    >
      {children}
    </button>
  );
}

function Separator() {
  return <div className="w-px h-[20px] bg-gray-300 mx-1" />;
}

const PASTE_SPECIAL_OPTIONS: Array<{
  value: SpreadsheetPasteSpecialMode;
}> = [
  { value: "values" },
  { value: "formats" },
  { value: "formula" },
  { value: "column-width" },
];

function PasteSpecialPicker({
  disabled,
  canPasteSpecial,
  onPaste,
  onPasteSpecial,
}: {
  disabled: boolean;
  canPasteSpecial: boolean;
  onPaste: () => void;
  onPasteSpecial: (mode: SpreadsheetPasteSpecialMode) => void;
}) {
  const { t } = useUiStrings();
  const [open, setOpen] = useState(false);
  const rootRef = useRef<HTMLDivElement>(null);
  const menuId = useId();
  const getPasteSpecialLabel = (mode: SpreadsheetPasteSpecialMode) => {
    switch (mode) {
      case "values":
        return t("toolbar.pasteSpecial.values");
      case "formats":
        return t("toolbar.pasteSpecial.formats");
      case "formula":
        return t("toolbar.pasteSpecial.formulas");
      case "column-width":
        return t("toolbar.pasteSpecial.columnWidths");
    }
  };
  const pasteTitle = disabled
    ? t("toolbar.pasteUnavailableWhileEditing")
    : t("toolbar.paste");
  const specialTitle = disabled
    ? t("toolbar.pasteSpecialUnavailableWhileEditing")
    : canPasteSpecial
      ? t("toolbar.pasteSpecial")
      : t("toolbar.pasteSpecialRequiresCopiedSelection");
  useDismissibleMenu(open, rootRef, setOpen);

  useEffect(() => {
    if (!canPasteSpecial || disabled) {
      setOpen(false);
    }
  }, [canPasteSpecial, disabled]);

  return (
    <div ref={rootRef} className="relative flex rounded-md border border-gray-300 bg-white">
      <button
        type="button"
        className={`px-3 py-1 text-[13px] min-w-[56px] h-[26px] flex items-center justify-center ${
          disabled
            ? "text-gray-400 cursor-not-allowed"
            : "text-gray-700 hover:bg-gray-100 active:bg-gray-200"
        }`}
        onClick={onPaste}
        title={pasteTitle}
        aria-label={pasteTitle}
        disabled={disabled}
      >
        {t("toolbar.paste")}
      </button>
      <button
        type="button"
        className={`px-2 py-1 text-[13px] h-[26px] flex items-center justify-center border-l border-gray-300 ${
          disabled || !canPasteSpecial
            ? "text-gray-400 cursor-not-allowed"
            : "text-gray-700 hover:bg-gray-100 active:bg-gray-200"
        }`}
        onClick={() => {
          if (disabled || !canPasteSpecial) return;
          setOpen((value) => !value);
        }}
        title={specialTitle}
        aria-label={specialTitle}
        aria-haspopup="menu"
        aria-expanded={open}
        aria-controls={menuId}
        disabled={disabled || !canPasteSpecial}
      >
        <ChevronDownIcon />
      </button>
      {open ? (
        <div
          id={menuId}
          role="menu"
          aria-label={t("toolbar.pasteSpecialOptions")}
          className="absolute left-0 top-full z-40 mt-1 w-[164px] rounded-md border border-gray-300 bg-white p-1 shadow-lg"
        >
          {PASTE_SPECIAL_OPTIONS.map((option) => (
            <button
              key={option.value}
              type="button"
              role="menuitem"
              aria-label={getPasteSpecialLabel(option.value)}
              className="flex w-full items-center rounded px-2 py-1.5 text-left text-[12px] text-gray-700 hover:bg-gray-100"
              onClick={() => {
                onPasteSpecial(option.value);
                setOpen(false);
              }}
            >
              {getPasteSpecialLabel(option.value)}
            </button>
          ))}
        </div>
      ) : null}
    </div>
  );
}

function ColorPickerButton({
  title,
  menuLabel,
  swatchLabel,
  moreColorsInputTestId,
  color,
  defaultColor,
  customColors,
  icon,
  onChange,
  onRememberCustomColor,
}: {
  title: string;
  menuLabel: string;
  swatchLabel: string;
  moreColorsInputTestId: string;
  color: string | undefined;
  defaultColor: string;
  customColors: string[];
  icon: React.ReactNode;
  onChange: (color: string | undefined) => void;
  onRememberCustomColor: (color: string) => void;
}) {
  const [open, setOpen] = useState(false);
  const [menuOffsetX, setMenuOffsetX] = useState(0);
  const rootRef = useRef<HTMLDivElement>(null);
  const moreColorsInputRef = useRef<HTMLInputElement>(null);
  const menuId = useId();
  const normalizedColor = normalizeDocumentColor(color);
  useDismissibleMenu(open, rootRef, setOpen);

  useEffect(() => {
    if (!open) {
      setMenuOffsetX(0);
      return;
    }

    const updateMenuOffset = () => {
      const root = rootRef.current;
      if (!root) return;

      const rect = root.getBoundingClientRect();
      const overflowRight = (rect.left + COLOR_MENU_WIDTH) - (window.innerWidth - COLOR_MENU_VIEWPORT_PADDING);
      const maxShiftLeft = Math.max(0, rect.left - COLOR_MENU_VIEWPORT_PADDING);
      const nextOffset = overflowRight > 0
        ? -Math.min(overflowRight, maxShiftLeft)
        : 0;
      setMenuOffsetX(nextOffset);
    };

    updateMenuOffset();
    window.addEventListener("resize", updateMenuOffset);
    return () => {
      window.removeEventListener("resize", updateMenuOffset);
    };
  }, [open]);

  const openMoreColors = () => {
    const input = moreColorsInputRef.current;
    if (!input) return;

    if ("showPicker" in input && typeof input.showPicker === "function") {
      try {
        input.showPicker();
        return;
      } catch {
        // Fall back to click() when showPicker is unavailable or blocked.
      }
    }

    input.click();
  };

  return (
    <div ref={rootRef} className="relative">
      <button
        type="button"
        className={`flex h-[26px] min-w-[28px] items-center justify-center gap-1 rounded px-2 text-[13px] ${
          normalizedColor ? "bg-gray-200" : "hover:bg-gray-200 active:bg-gray-300"
        } ${normalizedColor ? "hover:bg-gray-200 active:bg-gray-300" : ""}`}
        onClick={() => setOpen((value) => !value)}
        title={title}
        aria-label={title}
        aria-haspopup="menu"
        aria-expanded={open}
        aria-controls={menuId}
      >
        {icon}
        <ChevronDownIcon />
      </button>
      {open ? (
        <div
          id={menuId}
          role="menu"
          aria-label={menuLabel}
          className="absolute left-0 top-full z-40 mt-1.5 rounded-xl border border-gray-200 bg-white p-2.5 shadow-[0_18px_40px_rgba(15,23,42,0.16)]"
          style={{ width: COLOR_MENU_WIDTH, left: menuOffsetX }}
        >
          <ColorSwatchGrid
            colors={COLOR_PRESETS}
            selectedColor={normalizedColor}
            swatchLabel={swatchLabel}
            onSelect={(nextColor) => {
              onChange(nextColor);
              setOpen(false);
            }}
          />
          {customColors.length > 0 ? (
            <>
              <div className="mt-2.5 text-[12px] font-medium text-gray-700">Custom colors</div>
              <div className="mt-1.5">
                <ColorSwatchGrid
                  colors={customColors}
                  selectedColor={normalizedColor}
                  swatchLabel={swatchLabel}
                  onSelect={(nextColor) => {
                    onChange(nextColor);
                    setOpen(false);
                  }}
                />
              </div>
            </>
          ) : null}
          <button
            type="button"
            className="mt-3 text-left text-[13px] font-medium text-gray-800 hover:text-gray-950"
            onClick={openMoreColors}
          >
            More colors
          </button>
          <input
            ref={moreColorsInputRef}
            aria-label={`${title} more colors`}
            data-testid={moreColorsInputTestId}
            type="color"
            tabIndex={-1}
            className="sr-only"
            value={normalizedColor ?? defaultColor}
            onChange={(event) => {
              const nextColor = normalizeDocumentColor(event.target.value);
              if (!nextColor) return;
              if (!COLOR_PRESET_SET.has(nextColor)) {
                onRememberCustomColor(nextColor);
              }
              onChange(nextColor);
              setOpen(false);
            }}
          />
          <button
            type="button"
            className="mt-2.5 flex items-center gap-2 rounded-md px-1 py-1 text-[13px] text-gray-700 hover:bg-gray-100 hover:text-gray-900"
            onClick={() => {
              onChange(undefined);
              setOpen(false);
            }}
          >
            <ResetColorIcon />
            <span>Reset</span>
          </button>
        </div>
      ) : null}
    </div>
  );
}

function ColorSwatchGrid({
  colors,
  selectedColor,
  swatchLabel,
  onSelect,
}: {
  colors: string[];
  selectedColor: string | undefined;
  swatchLabel: string;
  onSelect: (color: string) => void;
}) {
  return (
    <div className="grid grid-cols-9 gap-[5px]">
      {colors.map((value) => {
        const color = normalizeDocumentColor(value);
        if (!color) return null;
        const selected = color === selectedColor;
        return (
          <button
            key={color}
            type="button"
            role="menuitemradio"
            aria-checked={selected}
            aria-label={`Use ${swatchLabel} ${color}`}
            className={`h-[26px] w-[26px] rounded-full transition-transform hover:scale-[1.04] ${
              selected ? "ring-2 ring-blue-300 ring-offset-2" : ""
            } ${color === "#ffffff" ? "border border-gray-200" : ""}`}
            style={{ backgroundColor: color }}
            onClick={() => onSelect(color)}
          />
        );
      })}
    </div>
  );
}

function TextColorIcon({ color }: { color: string | undefined }) {
  return (
    <span className="relative flex h-4 w-4 items-center justify-center">
      <svg width="16" height="16" viewBox="0 0 16 16" aria-hidden="true">
        <path
          d="m5 12.5 3-9 3 9M6 9.5h4"
          fill="none"
          stroke="currentColor"
          strokeWidth="1.4"
          strokeLinecap="round"
          strokeLinejoin="round"
        />
      </svg>
      <span
        className="absolute bottom-[-1px] left-1/2 h-[2.5px] w-[13px] -translate-x-1/2 rounded-full"
        style={{ backgroundColor: color ?? "#000000" }}
      />
    </span>
  );
}

function FillColorIcon({ color }: { color: string | undefined }) {
  return (
    <span className="relative flex h-4 w-4 items-center justify-center">
      <svg width="16" height="16" viewBox="0 0 16 16" aria-hidden="true">
        <path
          d="m9.9 2 2.7 2.7-4.8 4.8-3.4-3.4 4.8-4.8a.95.95 0 0 1 1.3 0Z"
          fill="none"
          stroke="currentColor"
          strokeWidth="1.25"
          strokeLinecap="round"
          strokeLinejoin="round"
        />
        <path
          d="m4.8 6.4 3.4 3.4"
          fill="none"
          stroke="currentColor"
          strokeWidth="1.25"
          strokeLinecap="round"
          strokeLinejoin="round"
        />
        <path
          d="M13 2.9c.13-.2.42-.2.55 0 .54.82 1.08 1.34 1.08 2a1.35 1.35 0 1 1-2.7 0c0-.66.54-1.18 1.07-2Z"
          fill="currentColor"
        />
      </svg>
      <span
        className="absolute bottom-[-1px] left-1/2 h-[2.5px] w-[13px] -translate-x-1/2 rounded-full"
        style={{ backgroundColor: color ?? "#9ca3af" }}
      />
    </span>
  );
}

function ResetColorIcon() {
  return (
    <span className="relative flex h-5 w-5 items-center justify-center rounded border border-gray-300 bg-white">
      <span
        className="absolute inset-[1px] rounded-sm bg-white"
        aria-hidden="true"
      />
      <span
        className="absolute inset-x-[2px] top-1/2 h-[1.5px] -rotate-45 rounded-full bg-blue-600"
        aria-hidden="true"
      />
      <span
        className="absolute inset-y-[2px] right-[5px] w-[1.5px] rotate-45 rounded-full bg-blue-600"
        aria-hidden="true"
      />
    </span>
  );
}

function AlignIcon({ type }: { type: "left" | "center" | "right" }) {
  const lines = type === "left"
    ? [12, 8, 10]
    : type === "center"
      ? [10, 12, 8]
      : [8, 10, 12];
  return (
    <svg width="14" height="12" viewBox="0 0 14 12">
      {lines.map((w, i) => (
        <rect
          key={i}
          x={type === "right" ? 14 - w : type === "center" ? (14 - w) / 2 : 0}
          y={i * 4 + 1}
          width={w}
          height={2}
          fill="currentColor"
        />
      ))}
    </svg>
  );
}

function VerticalAlignIcon({ type }: { type: "top" | "middle" | "bottom" }) {
  const y = type === "top" ? 1 : type === "middle" ? 5 : 9;
  return (
    <svg width="14" height="12" viewBox="0 0 14 12">
      <rect x="1" y="0.5" width="12" height="11" rx="1" fill="none" stroke="currentColor" strokeOpacity="0.35" />
      <rect x="2" y={y} width="10" height="2" fill="currentColor" />
    </svg>
  );
}

function MergeSplitIcon() {
  return (
    <svg width="16" height="16" viewBox="0 0 16 16" aria-hidden="true" className="shrink-0">
      <path
        d="M4.75 2.5H2.5v2.25M11.25 2.5h2.25v2.25M4.75 13.5H2.5v-2.25M11.25 13.5h2.25v-2.25"
        fill="none"
        stroke="currentColor"
        strokeWidth="1.5"
        strokeLinecap="round"
        strokeLinejoin="round"
      />
      <path
        d="M3.75 8h8.5M6 5.75 3.75 8 6 10.25M10 5.75 12.25 8 10 10.25"
        fill="none"
        stroke="currentColor"
        strokeWidth="1.5"
        strokeLinecap="round"
        strokeLinejoin="round"
      />
    </svg>
  );
}

const MERGE_OPTION_LABELS: Record<MergeSelectionMode, string> = {
  all: "Merge all",
  horizontal: "Merge horizontally",
  vertical: "Merge vertically",
};

function MergePicker({
  hasMerge,
  hasSingleSelectionRange,
  canMergeAll,
  canMergeHorizontally,
  canMergeVertically,
  onMergeAll,
  onMergeHorizontally,
  onMergeVertically,
  onSplit,
}: {
  hasMerge: boolean;
  hasSingleSelectionRange: boolean;
  canMergeAll: boolean;
  canMergeHorizontally: boolean;
  canMergeVertically: boolean;
  onMergeAll: () => void;
  onMergeHorizontally: () => void;
  onMergeVertically: () => void;
  onSplit: () => void;
}) {
  const [open, setOpen] = useState(false);
  const rootRef = useRef<HTMLDivElement>(null);
  const menuId = useId();
  const canOpenMenu =
    hasSingleSelectionRange &&
    (canMergeAll || canMergeHorizontally || canMergeVertically);
  const primaryDisabled = hasMerge ? false : !canMergeAll;
  const primaryTitle = hasMerge
    ? "Split merged cells in selection"
    : !hasSingleSelectionRange
      ? "Merge and split are only available for a single range"
      : canMergeAll
        ? "Merge selected cells"
        : "Merge selected cells (all) is unavailable for this selection";
  const menuTitle = !hasSingleSelectionRange
    ? "Merge options are only available for a single range"
    : canOpenMenu
      ? "Merge options"
      : "No merge options are available for this selection";
  const options: Array<{
    mode: MergeSelectionMode;
    enabled: boolean;
    onSelect: () => void;
  }> = [
    { mode: "all", enabled: canMergeAll, onSelect: onMergeAll },
    { mode: "horizontal", enabled: canMergeHorizontally, onSelect: onMergeHorizontally },
    { mode: "vertical", enabled: canMergeVertically, onSelect: onMergeVertically },
  ];
  useDismissibleMenu(open, rootRef, setOpen);

  useEffect(() => {
    if (canOpenMenu) return;
    setOpen(false);
  }, [canOpenMenu]);

  return (
    <div ref={rootRef} className="relative flex rounded-md border border-gray-300 bg-white">
      <button
        type="button"
        className={`px-2 py-1 text-[13px] min-w-[28px] h-[26px] flex items-center justify-center ${
          primaryDisabled
            ? "text-gray-400 cursor-not-allowed"
            : hasMerge
              ? "bg-blue-100 text-blue-900 hover:bg-blue-200 active:bg-blue-300"
              : "text-gray-700 hover:bg-gray-100 active:bg-gray-200"
        }`}
        onClick={hasMerge ? onSplit : onMergeAll}
        title={primaryTitle}
        aria-label={primaryTitle}
        disabled={primaryDisabled}
      >
        <MergeSplitIcon />
      </button>
      <button
        type="button"
        className={`px-2 py-1 text-[13px] h-[26px] flex items-center justify-center border-l border-gray-300 ${
          canOpenMenu
            ? hasMerge
              ? "bg-blue-100 text-blue-900 hover:bg-blue-200 active:bg-blue-300"
              : "text-gray-700 hover:bg-gray-100 active:bg-gray-200"
            : "text-gray-400 cursor-not-allowed"
        }`}
        onClick={() => {
          if (!canOpenMenu) return;
          setOpen((value) => !value);
        }}
        title={menuTitle}
        aria-label={menuTitle}
        aria-haspopup="menu"
        aria-expanded={open}
        aria-controls={menuId}
        disabled={!canOpenMenu}
      >
        <ChevronDownIcon />
      </button>
      {open ? (
        <div
          id={menuId}
          role="menu"
          aria-label="Merge options"
          className="absolute left-0 top-full z-40 mt-1 w-[188px] rounded-md border border-gray-300 bg-white p-1 shadow-lg"
        >
          {options.map((option) => (
            <button
              key={option.mode}
              type="button"
              role="menuitem"
              aria-label={MERGE_OPTION_LABELS[option.mode]}
              className={`flex w-full items-center rounded px-2 py-1.5 text-left text-[12px] ${
                option.enabled
                  ? "text-gray-700 hover:bg-gray-100"
                  : "text-gray-400 cursor-not-allowed"
              }`}
              onClick={() => {
                if (!option.enabled) return;
                option.onSelect();
                setOpen(false);
              }}
              disabled={!option.enabled}
            >
              {MERGE_OPTION_LABELS[option.mode]}
            </button>
          ))}
        </div>
      ) : null}
    </div>
  );
}

type DisplayFormatMenuOption = {
  label: string;
  displayFormat?: string;
  preview?: string;
  kind?: "preset" | "custom";
};

const DATE_ORDER_OPTIONS: Array<{ value: SpreadsheetSettings["dateOrderPreference"]; label: string }> = [
  { value: "dmy", label: "DMY" },
  { value: "mdy", label: "MDY" },
];

const LOCALE_OPTIONS: readonly SpreadsheetSettings["locale"][] = ["en-US", "fr-FR"];
const FUNCTION_LANGUAGE_OPTIONS: readonly SpreadsheetSettings["functionLanguage"][] = ["", "en", "fr"];
const DISPLAY_LANGUAGE_OPTIONS: readonly DisplayLanguageSetting[] = ["", "en", "fr"];

const BUILTIN_DISPLAY_FORMATS = new Set([
  DISPLAY_FORMAT_PLAIN_TEXT,
  DISPLAY_FORMAT_NUMBER,
  DISPLAY_FORMAT_PERCENT,
  DISPLAY_FORMAT_SCIENTIFIC,
  DISPLAY_FORMAT_DATE,
  DISPLAY_FORMAT_TIME,
  DISPLAY_FORMAT_DATE_TIME,
  DISPLAY_FORMAT_DURATION,
]);

function getDisplayFormatMenuSections(currencySymbol: string): DisplayFormatMenuOption[][] {
  return [
    [
      { label: "Automatic" },
      { label: "Plain text", displayFormat: DISPLAY_FORMAT_PLAIN_TEXT },
    ],
    [
      { label: "Number", displayFormat: DISPLAY_FORMAT_NUMBER, preview: "1,000.12" },
      { label: "Percent", displayFormat: DISPLAY_FORMAT_PERCENT, preview: "10.12%" },
      { label: "Scientific", displayFormat: DISPLAY_FORMAT_SCIENTIFIC, preview: "1.00E+03" },
    ],
    [
      {
        label: "Currency",
        displayFormat: buildCurrencyDisplayFormat(currencySymbol),
        preview: getCurrencyDisplayPreview(currencySymbol),
      },
      {
        label: "Currency rounded",
        displayFormat: buildCurrencyDisplayFormat(currencySymbol, true),
        preview: getCurrencyDisplayPreview(currencySymbol, true),
      },
    ],
    [
      { label: "Date", displayFormat: DISPLAY_FORMAT_DATE, preview: "9/26/2008" },
      { label: "Time", displayFormat: DISPLAY_FORMAT_TIME, preview: "3:59:00 PM" },
      { label: "Date time", displayFormat: DISPLAY_FORMAT_DATE_TIME, preview: "9/26/2008 15:59:00" },
      { label: "Duration", displayFormat: DISPLAY_FORMAT_DURATION, preview: "24:01:00" },
    ],
    [
      { label: "Custom format ...", kind: "custom" },
    ],
  ];
}

function isCustomDisplayFormatValue(value: string | undefined, currencySymbol: string): value is string {
  return !!value
    && !BUILTIN_DISPLAY_FORMATS.has(value)
    && value !== buildCurrencyDisplayFormat(currencySymbol)
    && value !== buildCurrencyDisplayFormat(currencySymbol, true);
}

function DisplayFormatControls({
  currencySymbol,
  locale,
  functionLanguage,
  dateOrderPreference,
  decimalSeparator,
  thousandsSeparator,
  previewCell,
  previewCellLabel,
  value,
  onChange,
}: {
  currencySymbol: string;
  locale?: string;
  functionLanguage?: SpreadsheetSettings["functionLanguage"];
  dateOrderPreference: SpreadsheetSettings["dateOrderPreference"];
  decimalSeparator: string;
  thousandsSeparator: string;
  previewCell?: CellData;
  previewCellLabel: string;
  value: string | undefined;
  onChange: (value: string | undefined) => void;
}) {
  const [open, setOpen] = useState(false);
  const [customFormatOpen, setCustomFormatOpen] = useState(false);
  const rootRef = useRef<HTMLDivElement>(null);
  const menuId = useId();
  const currentLabel = getDisplayFormatLabel(value, currencySymbol);
  const customPreview = isCustomDisplayFormatValue(value, currencySymbol) ? value : "Type a pattern";
  const currencyDisplayFormat = buildCurrencyDisplayFormat(currencySymbol);
  const currencyRoundedDisplayFormat = buildCurrencyDisplayFormat(currencySymbol, true);
  const displayFormatMenuSections = getDisplayFormatMenuSections(currencySymbol);
  useDismissibleMenu(open, rootRef, setOpen);

  return (
    <div ref={rootRef} className="relative flex items-center gap-1">
      <FormatShortcutButton
        title="Currency format"
        active={value === currencyDisplayFormat || value === currencyRoundedDisplayFormat}
        onClick={() => onChange(currencyDisplayFormat)}
      >
        {currencySymbol}
      </FormatShortcutButton>
      <FormatShortcutButton
        title="Percent format"
        active={value === DISPLAY_FORMAT_PERCENT}
        onClick={() => onChange(DISPLAY_FORMAT_PERCENT)}
      >
        %
      </FormatShortcutButton>
      <FormatShortcutButton
        title="Decrease decimal places"
        onClick={() => onChange(stepDisplayFormatFractionDigits(value, -1))}
      >
        <DecimalStepIcon direction="down" />
      </FormatShortcutButton>
      <FormatShortcutButton
        title="Increase decimal places"
        onClick={() => onChange(stepDisplayFormatFractionDigits(value, 1))}
      >
        <DecimalStepIcon direction="up" />
      </FormatShortcutButton>
      <button
        type="button"
        data-testid="display-format-button"
        className={`flex h-[28px] items-center justify-center gap-1 rounded-md px-2 text-[13px] text-gray-700 transition-colors ${
          open
            ? "bg-gray-200"
            : "hover:bg-gray-200 active:bg-gray-300"
        }`}
        onClick={() => setOpen((next) => !next)}
        title="Number format"
        aria-label={`Number format: ${currentLabel}`}
        aria-haspopup="menu"
        aria-expanded={open}
        aria-controls={menuId}
      >
        <span className="font-medium tracking-tight text-[15px] leading-none text-gray-700">
          123
        </span>
        <ChevronDownIcon />
      </button>
      {open ? (
        <div
          id={menuId}
          role="menu"
          aria-label="Number format options"
          className="absolute left-0 top-full z-40 mt-1.5 w-[320px] rounded-xl border border-gray-200 bg-white p-1.5 shadow-[0_16px_40px_rgba(15,23,42,0.16)]"
        >
          {displayFormatMenuSections.map((section, sectionIndex) => (
            <div
              key={sectionIndex}
              className={`${sectionIndex > 0 ? "mt-1.5 border-t border-gray-200 pt-1.5" : ""}`}
            >
              {section.map((option) => {
                const selected = option.kind === "custom"
                  ? isCustomDisplayFormatValue(value, currencySymbol)
                  : option.displayFormat === value || (!option.displayFormat && !value);
                const preview = option.kind === "custom"
                  ? customPreview
                  : (option.preview ?? "");
                return (
                  <button
                    key={`${option.label}-${option.displayFormat ?? "automatic"}`}
                    type="button"
                    role={option.kind === "custom" ? "menuitem" : "menuitemradio"}
                    aria-checked={option.kind === "custom" ? undefined : selected}
                    className="grid w-full grid-cols-[18px_minmax(0,1fr)_auto] items-center gap-2.5 rounded-lg px-2.5 py-2 text-left hover:bg-gray-100"
                    onClick={() => {
                      if (option.kind === "custom") {
                        setOpen(false);
                        setCustomFormatOpen(true);
                        return;
                      }
                      onChange(option.displayFormat);
                      setOpen(false);
                    }}
                  >
                    <span className="text-[14px] text-gray-700" aria-hidden="true">
                      {selected ? "\u2713" : ""}
                    </span>
                    <span className="truncate text-[14px] text-gray-800">{option.label}</span>
                    <span className="truncate text-[13px] text-gray-500">{preview}</span>
                  </button>
                );
              })}
            </div>
          ))}
        </div>
      ) : null}
      {customFormatOpen ? (
        <CustomDisplayFormatModal
          initialValue={value ?? ""}
          locale={locale}
          functionLanguage={functionLanguage}
          dateOrderPreference={dateOrderPreference}
          decimalSeparator={decimalSeparator}
          thousandsSeparator={thousandsSeparator}
          previewCell={previewCell}
          previewCellLabel={previewCellLabel}
          onCancel={() => setCustomFormatOpen(false)}
          onSave={(nextValue) => {
            onChange(nextValue);
            setCustomFormatOpen(false);
          }}
        />
      ) : null}
    </div>
  );
}

function FormatShortcutButton({
  children,
  title,
  active,
  onClick,
  disabled,
}: {
  children: React.ReactNode;
  title: string;
  active?: boolean;
  onClick: () => void;
  disabled?: boolean;
}) {
  return (
    <button
      type="button"
      title={title}
      aria-label={title}
      onClick={onClick}
      disabled={disabled}
      className={`flex h-[28px] min-w-[30px] items-center justify-center rounded-md px-2 text-[18px] text-gray-700 transition-colors ${
        disabled
          ? "cursor-not-allowed text-gray-300"
          : active
          ? "bg-gray-200"
          : "hover:bg-gray-200 active:bg-gray-300"
      }`}
    >
      {children}
    </button>
  );
}

function GearIcon() {
  return (
    <svg width="14" height="14" viewBox="0 0 14 14" aria-hidden="true">
      <path
        d="M5.8 1.2h2.4l.3 1.4c.4.1.8.3 1.1.5l1.3-.7 1.7 1.7-.7 1.3c.2.3.4.7.5 1.1l1.4.3v2.4l-1.4.3c-.1.4-.3.8-.5 1.1l.7 1.3-1.7 1.7-1.3-.7c-.3.2-.7.4-1.1.5l-.3 1.4H5.8l-.3-1.4c-.4-.1-.8-.3-1.1-.5l-1.3.7-1.7-1.7.7-1.3c-.2-.3-.4-.7-.5-1.1L1 8.2V5.8l1.4-.3c.1-.4.3-.8.5-1.1l-.7-1.3 1.7-1.7 1.3.7c.3-.2.7-.4 1.1-.5z"
        fill="none"
        stroke="currentColor"
        strokeWidth="1.1"
        strokeLinejoin="round"
      />
      <circle cx="7" cy="7" r="2.1" fill="none" stroke="currentColor" strokeWidth="1.1" />
    </svg>
  );
}

function ClearFormattingIcon() {
  return (
    <svg width="14" height="14" viewBox="0 0 14 14" aria-hidden="true">
      <path
        d="M4.4 2.2h4.2"
        fill="none"
        stroke="currentColor"
        strokeWidth="1.1"
        strokeLinecap="round"
      />
      <path
        d="M7 2.2v3.5"
        fill="none"
        stroke="currentColor"
        strokeWidth="1.1"
        strokeLinecap="round"
      />
      <path
        d="M5.1 5.7h3.8"
        fill="none"
        stroke="currentColor"
        strokeWidth="1.1"
        strokeLinecap="round"
      />
      <path
        d="M2.2 11.2 11.8 2.8"
        fill="none"
        stroke="currentColor"
        strokeWidth="1.35"
        strokeLinecap="round"
      />
      <path
        d="M8.1 8.4 10.7 11.2h1.1"
        fill="none"
        stroke="currentColor"
        strokeWidth="1.1"
        strokeLinecap="round"
        strokeLinejoin="round"
      />
    </svg>
  );
}

function CustomDisplayFormatModal({
  initialValue,
  locale,
  functionLanguage,
  dateOrderPreference,
  decimalSeparator,
  thousandsSeparator,
  previewCell,
  previewCellLabel,
  onCancel,
  onSave,
}: {
  initialValue: string;
  locale?: string;
  functionLanguage?: SpreadsheetSettings["functionLanguage"];
  dateOrderPreference: SpreadsheetSettings["dateOrderPreference"];
  decimalSeparator: string;
  thousandsSeparator: string;
  previewCell?: CellData;
  previewCellLabel: string;
  onCancel: () => void;
  onSave: (value: string | undefined) => void;
}) {
  const dialogId = useId();
  const inputId = useId();
  const inputRef = useRef<HTMLInputElement>(null);
  const [draft, setDraft] = useState(initialValue);

  useEffect(() => {
    setDraft(initialValue);
  }, [initialValue]);

  useEffect(() => {
    inputRef.current?.focus();
    inputRef.current?.select();
  }, []);

  useEffect(() => {
    const handleKeyDown = (event: KeyboardEvent) => {
      if (event.key === "Escape") onCancel();
    };
    document.addEventListener("keydown", handleKeyDown);
    return () => {
      document.removeEventListener("keydown", handleKeyDown);
    };
  }, [onCancel]);

  const handleApply = () => {
    const trimmed = draft.trim();
    onSave(trimmed || undefined);
  };
  const trimmedDraft = draft.trim();
  const previewBaseCell = previewCell && previewCell.input.trim() !== ""
    ? previewCell
    : DEFAULT_CUSTOM_FORMAT_PREVIEW_CELL;
  const previewSourceLabel = previewBaseCell === previewCell
    ? previewCellLabel
    : "sample";
  const previewDisplay = formatCellDisplay(
    {
      ...previewBaseCell,
      format: trimmedDraft
        ? {
          ...previewBaseCell.format,
          displayFormat: trimmedDraft,
        }
        : previewBaseCell.format,
    },
    locale,
    dateOrderPreference,
    decimalSeparator,
    thousandsSeparator,
    functionLanguage,
  );

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center bg-black/30 p-4"
      onMouseDown={(event) => {
        if (event.target === event.currentTarget) onCancel();
      }}
    >
      <form
        id={dialogId}
        role="dialog"
        aria-modal="true"
        aria-label="Custom number format"
        className="w-full max-w-[480px] rounded-2xl border border-gray-200 bg-white p-5 shadow-[0_24px_64px_rgba(15,23,42,0.24)]"
        onSubmit={(event) => {
          event.preventDefault();
          handleApply();
        }}
      >
        <div className="flex items-center justify-between">
          <h2 className="text-[18px] font-semibold text-gray-900">Custom format</h2>
          <button
            type="button"
            className="rounded-md px-2 py-1 text-[13px] text-gray-500 hover:bg-gray-100"
            onClick={onCancel}
            aria-label="Close custom number format"
          >
            Close
          </button>
        </div>
        <div className="mt-4 space-y-3">
          <p className="text-[13px] leading-5 text-gray-600">
            Type a spreadsheet display pattern to control how the selected cells render.
          </p>
          <label className="block" htmlFor={inputId}>
            <span className="mb-1 block text-[13px] font-medium text-gray-700">Format pattern</span>
            <input
              id={inputId}
              ref={inputRef}
              type="text"
              className="h-[38px] w-full rounded-lg border border-gray-300 px-3 text-[14px] text-gray-800"
              value={draft}
              placeholder="#,##0.00"
              onChange={(event) => setDraft(event.target.value)}
            />
          </label>
          <p className="text-[12px] text-gray-500">
            Examples: <code>#,##0.00</code>, <code>0.00%</code>, <code>yyyy-mm-dd</code>, <code>[h]:mm:ss</code>
          </p>
          <div className="rounded-xl border border-gray-200 bg-gray-50 px-3 py-2.5">
            <div className="flex items-center justify-between gap-3">
              <span className="text-[12px] font-medium uppercase tracking-[0.08em] text-gray-500">
                Preview
              </span>
              <span className="text-[12px] text-gray-500">
                {previewSourceLabel === "sample"
                  ? "Using sample value 1234.56"
                  : `Using ${previewSourceLabel}: ${previewBaseCell.input}`}
              </span>
            </div>
            <div
              data-testid="custom-format-preview"
              className="mt-2 truncate text-[18px] font-medium tracking-tight text-gray-900"
              style={{ color: previewDisplay.color ?? undefined }}
            >
              {previewDisplay.text}
            </div>
          </div>
        </div>
        <div className="mt-5 flex justify-end gap-2">
          <button
            type="button"
            className="rounded-lg border border-gray-300 px-3 py-2 text-[13px] text-gray-700 hover:bg-gray-50"
            onClick={onCancel}
          >
            Cancel
          </button>
          <button
            type="submit"
            className="rounded-lg bg-blue-600 px-3 py-2 text-[13px] font-medium text-white hover:bg-blue-700"
          >
            Apply
          </button>
        </div>
      </form>
    </div>
  );
}

function SettingsModal({
  initialSettings,
  initialDisplayLanguage,
  onCancel,
  onSave,
}: {
  initialSettings: SpreadsheetSettings;
  initialDisplayLanguage: DisplayLanguageSetting;
  onCancel: () => void;
  onSave: (settings: SpreadsheetSettings, displayLanguage: DisplayLanguageSetting) => void;
}) {
  const dialogId = useId();
  const [draft, setDraft] = useState<SpreadsheetSettings>(initialSettings);
  const [draftDisplayLanguage, setDraftDisplayLanguage] = useState<DisplayLanguageSetting>(initialDisplayLanguage);

  useEffect(() => {
    setDraft(initialSettings);
  }, [initialSettings]);

  useEffect(() => {
    setDraftDisplayLanguage(initialDisplayLanguage);
  }, [initialDisplayLanguage]);

  useEffect(() => {
    const handleKeyDown = (event: KeyboardEvent) => {
      if (event.key === "Escape") onCancel();
    };
    document.addEventListener("keydown", handleKeyDown);
    return () => {
      document.removeEventListener("keydown", handleKeyDown);
    };
  }, [onCancel]);

  const uiLanguage = resolveDisplayLanguage({ displayLanguage: draftDisplayLanguage });
  const resolvedFormulaLanguage = resolveFormulaLocale({
    locale: draft.locale,
    functionLanguage: draft.functionLanguage,
  });
  const resolvedDateOrder = draft.dateOrderPreference === "browser"
    ? resolveTemporalLocale(draft.locale).dateOrder.toUpperCase()
    : draft.dateOrderPreference.toUpperCase();
  const resolvedSeparators = resolveNumericSeparators({
    locale: draft.locale,
    decimalSeparator: draft.decimalSeparator,
    thousandsSeparator: draft.thousandsSeparator,
  });
  const localeOptions = LOCALE_OPTIONS.map((value) => ({
    value,
    label: getUiMessage(
      uiLanguage,
      value === "fr-FR" ? "language.frenchFrance" : "language.englishUnitedStates",
    ),
  }));
  const functionLanguageOptions = FUNCTION_LANGUAGE_OPTIONS.map((value) => ({
    value,
    label: value === ""
      ? getUiMessage(uiLanguage, "common.autoCurrent", {
        value: getResolvedUiLanguageName(uiLanguage, resolvedFormulaLanguage),
      })
      : getResolvedUiLanguageName(uiLanguage, value),
  }));
  const displayLanguageOptions = DISPLAY_LANGUAGE_OPTIONS.map((value) => ({
    value,
    label: getResolvedUiLanguageLabel(uiLanguage, value),
  }));
  const formatSeparatorLabel = (value: string) => {
    if (value === "") return getUiMessage(uiLanguage, "common.none");
    if (value === " ") return getUiMessage(uiLanguage, "common.space");
    return `"${value}"`;
  };
  const t = (key: Parameters<typeof getUiMessage>[1], values?: Record<string, string | number>) =>
    getUiMessage(uiLanguage, key, values);

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center bg-black/30 p-4"
      onMouseDown={(event) => {
        if (event.target === event.currentTarget) onCancel();
      }}
    >
      <div
        id={dialogId}
        role="dialog"
        aria-modal="true"
        aria-label={t("settings.dialogLabel")}
        className="w-full max-w-[420px] rounded-2xl border border-gray-200 bg-white p-5 shadow-[0_24px_64px_rgba(15,23,42,0.24)]"
      >
        <div className="flex items-center justify-between">
          <h2 className="text-[18px] font-semibold text-gray-900">{t("settings.title")}</h2>
          <button
            type="button"
            className="rounded-md px-2 py-1 text-[13px] text-gray-500 hover:bg-gray-100"
            onClick={onCancel}
            aria-label={t("settings.close")}
          >
            {t("settings.close")}
          </button>
        </div>
        <div className="mt-4 space-y-4">
          <label className="block">
            <span className="mb-1 block text-[13px] font-medium text-gray-700">{t("settings.locale")}</span>
            <select
              className="h-[36px] w-full rounded-lg border border-gray-300 bg-white px-3 text-[14px] text-gray-800"
              value={draft.locale}
              onChange={(event) => setDraft((current) => ({
                ...current,
                locale: event.target.value,
              }))}
            >
              {localeOptions.map((option) => (
                <option key={option.value} value={option.value}>{option.label}</option>
              ))}
            </select>
          </label>
          <label className="block">
            <span className="mb-1 block text-[13px] font-medium text-gray-700">
              {t("settings.displayLanguage")}
            </span>
            <select
              className="h-[36px] w-full rounded-lg border border-gray-300 bg-white px-3 text-[14px] text-gray-800"
              value={draftDisplayLanguage}
              onChange={(event) => setDraftDisplayLanguage(event.target.value as DisplayLanguageSetting)}
            >
              {displayLanguageOptions.map((option) => (
                <option key={option.value || "auto"} value={option.value}>{option.label}</option>
              ))}
            </select>
          </label>
          <label className="block">
            <span className="mb-1 block text-[13px] font-medium text-gray-700">{t("settings.functionLanguage")}</span>
            <select
              className="h-[36px] w-full rounded-lg border border-gray-300 bg-white px-3 text-[14px] text-gray-800"
              value={draft.functionLanguage}
              onChange={(event) => setDraft((current) => ({
                ...current,
                functionLanguage: event.target.value as SpreadsheetSettings["functionLanguage"],
              }))}
            >
              {functionLanguageOptions.map((option) => (
                <option key={option.value || "auto"} value={option.value}>
                  {option.label}
                </option>
              ))}
            </select>
          </label>
          <label className="block">
            <span className="mb-1 block text-[13px] font-medium text-gray-700">{t("settings.defaultCurrency")}</span>
            <input
              type="text"
              className="h-[36px] w-full rounded-lg border border-gray-300 px-3 text-[14px] text-gray-800"
              value={draft.currencySymbol}
              placeholder="$"
              onChange={(event) => setDraft((current) => ({
                ...current,
                currencySymbol: event.target.value,
              }))}
            />
          </label>
          <label className="block">
            <span className="mb-1 block text-[13px] font-medium text-gray-700">{t("settings.dateOrder")}</span>
            <select
              className="h-[36px] w-full rounded-lg border border-gray-300 bg-white px-3 text-[14px] text-gray-800"
              value={draft.dateOrderPreference}
              onChange={(event) => setDraft((current) => ({
                ...current,
                dateOrderPreference: event.target.value as SpreadsheetSettings["dateOrderPreference"],
              }))}
            >
              <option value="browser">{t("common.autoCurrent", { value: resolvedDateOrder })}</option>
              {DATE_ORDER_OPTIONS.map((option) => (
                <option key={option.value} value={option.value}>{option.label}</option>
              ))}
            </select>
          </label>
          <label className="block">
            <span className="mb-1 block text-[13px] font-medium text-gray-700">
              {t("settings.decimalSeparator")}
            </span>
            <input
              type="text"
              className="h-[36px] w-full rounded-lg border border-gray-300 px-3 text-[14px] text-gray-800"
              value={draft.decimalSeparator}
              placeholder={t("common.autoCurrent", {
                value: formatSeparatorLabel(resolvedSeparators.decimalSeparator),
              })}
              onChange={(event) => setDraft((current) => ({
                ...current,
                decimalSeparator: event.target.value,
              }))}
            />
          </label>
          <label className="block">
            <span className="mb-1 block text-[13px] font-medium text-gray-700">
              {t("settings.thousandsSeparator")}
            </span>
            <input
              type="text"
              className="h-[36px] w-full rounded-lg border border-gray-300 px-3 text-[14px] text-gray-800"
              value={draft.thousandsSeparator}
              placeholder={t("common.autoCurrent", {
                value: formatSeparatorLabel(resolvedSeparators.thousandsSeparator),
              })}
              onChange={(event) => setDraft((current) => ({
                ...current,
                thousandsSeparator: event.target.value,
              }))}
            />
          </label>
          <p className="text-[12px] text-gray-500">
            {t("settings.separatorDefaultsHint")}
          </p>
        </div>
        <div className="mt-5 flex justify-end gap-2">
          <button
            type="button"
            className="rounded-lg border border-gray-300 px-3 py-2 text-[13px] text-gray-700 hover:bg-gray-50"
            onClick={onCancel}
          >
            {t("settings.cancel")}
          </button>
          <button
            type="button"
            className="rounded-lg bg-blue-600 px-3 py-2 text-[13px] font-medium text-white hover:bg-blue-700"
            onClick={() => onSave(draft, draftDisplayLanguage)}
          >
            {t("settings.apply")}
          </button>
        </div>
      </div>
    </div>
  );
}

function DecimalStepIcon({ direction }: { direction: "down" | "up" }) {
  return (
    <span className="flex items-center gap-[1px] text-[14px] leading-none">
      <span className="font-medium tracking-tight">.0</span>
      <span aria-hidden="true" className="text-[11px]">
        {direction === "up" ? "\u2192" : "\u2190"}
      </span>
    </span>
  );
}

function getFontFamilyLabel(value: string | undefined): string {
  if (!value) return "Default";
  return FONT_FAMILY_OPTIONS.find((option) => option.value === value)?.label ?? "Custom";
}

function toFormatFontSizeValue(fontSize: number | undefined): number | undefined {
  const normalized = normalizeCellFontSize(fontSize);
  if (normalized === undefined) return undefined;
  return normalized === CELL_TEXT_SIZE ? undefined : normalized;
}

function FontFamilyPicker({
  value,
  onChange,
}: {
  value: string | undefined;
  onChange: (value: string | undefined) => void;
}) {
  const [open, setOpen] = useState(false);
  const rootRef = useRef<HTMLDivElement>(null);
  const menuRef = useRef<HTMLDivElement>(null);
  const menuId = useId();
  const options = value && !FONT_FAMILY_OPTIONS.some((option) => option.value === value)
    ? [{ label: "Custom", value }, ...FONT_FAMILY_OPTIONS]
    : FONT_FAMILY_OPTIONS;
  const currentLabel = getFontFamilyLabel(value);
  useDismissibleMenu(open, rootRef, setOpen);

  useEffect(() => {
    if (!open) return;

    requestAnimationFrame(() => {
      const selected = menuRef.current?.querySelector<HTMLElement>(
        '[role="menuitemradio"][aria-checked="true"]',
      );
      if (selected && typeof selected.scrollIntoView === "function") {
        selected.scrollIntoView({ block: "nearest" });
      }
    });
  }, [open]);

  return (
    <div ref={rootRef} className="relative">
      <button
        type="button"
        data-testid="font-family-button"
        title="Font family"
        className={`flex h-[28px] min-w-[132px] max-w-[168px] items-center justify-between gap-2 rounded-md border border-gray-300 bg-white px-3 text-[13px] text-gray-700 transition-colors ${
          open
            ? "bg-gray-100"
            : "hover:bg-gray-50 active:bg-gray-100"
        }`}
        onClick={() => setOpen((next) => !next)}
        aria-label={`Font family: ${currentLabel}`}
        aria-haspopup="menu"
        aria-expanded={open}
        aria-controls={menuId}
      >
        <span
          className="truncate"
          style={value ? { fontFamily: value } : undefined}
        >
          {currentLabel}
        </span>
        <ChevronDownIcon />
      </button>
      {open ? (
        <div
          ref={menuRef}
          id={menuId}
          role="menu"
          aria-label="Font family options"
          className="absolute left-0 top-full z-40 mt-1.5 max-h-[min(70vh,560px)] w-[260px] overflow-y-auto overscroll-contain rounded-xl border border-gray-200 bg-white p-1.5 shadow-[0_16px_40px_rgba(15,23,42,0.16)]"
        >
          <button
            type="button"
            role="menuitemradio"
            aria-label="Font family option: Default"
            aria-checked={!value}
            className="grid w-full grid-cols-[18px_minmax(0,1fr)] items-center gap-2.5 rounded-lg px-2.5 py-2 text-left hover:bg-gray-100"
            onClick={() => {
              onChange(undefined);
              setOpen(false);
            }}
          >
            <span className="text-[14px] text-gray-700" aria-hidden="true">
              {!value ? "\u2713" : ""}
            </span>
            <span className="truncate text-[14px] text-gray-800">Default</span>
          </button>
          <div className="mt-1.5 border-t border-gray-200 pt-1.5">
            {options.map((option) => {
              const selected = option.value === value;
              return (
                <button
                  key={option.value}
                  type="button"
                  role="menuitemradio"
                  aria-label={`Font family option: ${option.label}`}
                  aria-checked={selected}
                  className="grid w-full grid-cols-[18px_minmax(0,1fr)] items-center gap-2.5 rounded-lg px-2.5 py-2 text-left hover:bg-gray-100"
                  onClick={() => {
                    onChange(option.value);
                    setOpen(false);
                  }}
                >
                  <span className="text-[14px] text-gray-700" aria-hidden="true">
                    {selected ? "\u2713" : ""}
                  </span>
                  <span
                    className="truncate text-[14px] text-gray-800"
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

function FontSizeControls({
  value,
  onChange,
}: {
  value: number;
  onChange: (value: number | undefined) => void;
}) {
  const [draft, setDraft] = useState(String(value));

  useEffect(() => {
    setDraft(String(value));
  }, [value]);

  const commitDraft = () => {
    const normalized = normalizeCellFontSize(Number.parseInt(draft, 10));
    if (normalized === undefined) {
      setDraft(String(value));
      return;
    }
    onChange(toFormatFontSizeValue(normalized));
  };

  const decrement = () => {
    onChange(toFormatFontSizeValue(value - 1));
  };

  const increment = () => {
    onChange(toFormatFontSizeValue(value + 1));
  };

  return (
    <div className="flex items-center gap-1">
      <FormatShortcutButton
        title="Decrease font size"
        onClick={decrement}
        disabled={value <= MIN_CELL_FONT_SIZE}
      >
        <span className="text-[20px] leading-none">-</span>
      </FormatShortcutButton>
      <input
        aria-label="Font size"
        title="Font size"
        inputMode="numeric"
        className="h-[28px] w-[44px] rounded-md border border-gray-300 bg-white px-1 text-center text-[13px] text-gray-700 outline-none transition-colors focus:border-blue-500 focus:ring-1 focus:ring-blue-500"
        value={draft}
        onChange={(event) => {
          const next = event.target.value.replace(/[^\d]/g, "");
          setDraft(next);
        }}
        onBlur={commitDraft}
        onKeyDown={(event) => {
          if (event.key === "Enter") {
            commitDraft();
            event.currentTarget.blur();
          } else if (event.key === "Escape") {
            setDraft(String(value));
            event.currentTarget.blur();
          }
        }}
      />
      <FormatShortcutButton
        title="Increase font size"
        onClick={increment}
        disabled={value >= MAX_CELL_FONT_SIZE}
      >
        <span className="text-[20px] leading-none">+</span>
      </FormatShortcutButton>
    </div>
  );
}

function WrapPicker({
  value,
  onChange,
}: {
  value: CellWrapStyle;
  onChange: (value: CellWrapStyle) => void;
}) {
  const [open, setOpen] = useState(false);
  const rootRef = useRef<HTMLDivElement>(null);
  const menuId = useId();
  const options: Array<{ value: CellWrapStyle; label: string }> = [
    { value: "overflow", label: "Overflow" },
    { value: "wrap", label: "Wrap" },
    { value: "clip", label: "Clip" },
  ];
  useDismissibleMenu(open, rootRef, setOpen);

  return (
    <div ref={rootRef} className="relative">
      <button
        className={`px-2 py-1 text-[13px] rounded min-w-[28px] h-[26px] flex items-center justify-center gap-1 hover:bg-gray-200 active:bg-gray-300 ${
          value !== "overflow" ? "bg-gray-200" : ""
        }`}
        onClick={() => setOpen((next) => !next)}
        title="Text wrapping"
        aria-label="Text wrapping"
        aria-haspopup="menu"
        aria-expanded={open}
        aria-controls={menuId}
      >
        <WrapStyleIcon value={value} />
        <ChevronDownIcon />
      </button>
      {open ? (
        <div
          id={menuId}
          role="menu"
          aria-label="Text wrapping options"
          className="absolute left-0 top-full z-40 mt-1 w-[136px] rounded-md border border-gray-300 bg-white p-1 shadow-lg"
        >
          {options.map((option) => {
            const selected = option.value === value;
            return (
              <button
                key={option.value}
                role="menuitemradio"
                aria-checked={selected}
                className="flex w-full items-center gap-2 rounded px-2 py-1.5 text-left text-[12px] hover:bg-gray-100"
                onClick={() => {
                  onChange(option.value);
                  setOpen(false);
                }}
              >
                <span className="w-3 shrink-0 text-[12px] text-blue-600" aria-hidden="true">
                  {selected ? "\u2713" : ""}
                </span>
                <WrapStyleIcon value={option.value} />
                <span>{option.label}</span>
              </button>
            );
          })}
        </div>
      ) : null}
    </div>
  );
}

function WrapStyleIcon({ value }: { value: CellWrapStyle }) {
  if (value === "wrap") {
    return (
      <svg width="14" height="14" viewBox="0 0 14 14" aria-hidden="true" className="shrink-0">
        <path d="M2 2.5v9" fill="none" stroke="currentColor" strokeWidth="1.2" strokeLinecap="round" />
        <path d="M5 4h6" fill="none" stroke="currentColor" strokeWidth="1.2" strokeLinecap="round" />
        <path d="M5 7h4a2 2 0 1 1 0 4H7.5" fill="none" stroke="currentColor" strokeWidth="1.2" strokeLinecap="round" strokeLinejoin="round" />
        <path d="M7.5 9.6 5.7 11l1.8 1.4" fill="none" stroke="currentColor" strokeWidth="1.2" strokeLinecap="round" strokeLinejoin="round" />
      </svg>
    );
  }

  if (value === "clip") {
    return (
      <svg width="14" height="14" viewBox="0 0 14 14" aria-hidden="true" className="shrink-0">
        <path d="M2 2.5v9M12 2.5v9" fill="none" stroke="currentColor" strokeWidth="1.2" strokeLinecap="round" />
        <path d="M4.5 4h5M4.5 10h5" fill="none" stroke="currentColor" strokeWidth="1.2" strokeLinecap="round" />
      </svg>
    );
  }

  return (
    <svg width="14" height="14" viewBox="0 0 14 14" aria-hidden="true" className="shrink-0">
      <path d="M2 2.5v9" fill="none" stroke="currentColor" strokeWidth="1.2" strokeLinecap="round" />
      <path d="M5 4h7M5 7h7M5 10h5" fill="none" stroke="currentColor" strokeWidth="1.2" strokeLinecap="round" />
    </svg>
  );
}

function BorderPicker({
  active,
  color,
  width,
  lineStyle,
  onColorChange,
  onWidthChange,
  onLineStyleChange,
  onApply,
}: {
  active: boolean;
  color: string;
  width: number;
  lineStyle: BorderLineStyle;
  onColorChange: (color: string) => void;
  onWidthChange: (width: number) => void;
  onLineStyleChange: (lineStyle: BorderLineStyle) => void;
  onApply: (preset: BorderPreset) => void;
}) {
  const [open, setOpen] = useState(false);
  const [strokeMenuOpen, setStrokeMenuOpen] = useState(false);
  const rootRef = useRef<HTMLDivElement>(null);
  const menuId = useId();

  useEffect(() => {
    if (!open) setStrokeMenuOpen(false);
  }, [open]);
  useDismissibleMenu(open, rootRef, setOpen);

  return (
    <div ref={rootRef} className="relative">
      <button
        className={`px-2 py-1 text-[13px] rounded min-w-[28px] h-[26px] flex items-center justify-center gap-1 hover:bg-gray-200 active:bg-gray-300 ${
          active ? "bg-gray-200" : ""
        }`}
        onClick={() => setOpen((value) => !value)}
        title="Borders"
        aria-label="Borders"
        aria-haspopup="menu"
        aria-expanded={open}
        aria-controls={menuId}
      >
        <BorderButtonIcon color={color} width={width} />
        <ChevronDownIcon />
      </button>
      {open ? (
        <div
          id={menuId}
          role="menu"
          aria-label="Border options"
          className="absolute left-0 top-full z-40 mt-1 flex min-w-[228px] gap-2 rounded-lg border border-gray-300 bg-white p-2 shadow-lg"
        >
          <div className="grid grid-cols-5 gap-1">
            {BORDER_PRESET_OPTIONS.map((option) => (
              <button
                key={option.value}
                type="button"
                role="menuitem"
                aria-label={option.label}
                title={option.label}
                className="flex h-8 w-8 items-center justify-center rounded-md text-gray-700 hover:bg-gray-100"
                onClick={() => {
                  onApply(option.value);
                  setStrokeMenuOpen(false);
                  setOpen(false);
                }}
              >
                <BorderPresetIcon preset={option.value} color={color} width={width} />
              </button>
            ))}
          </div>
          <div className="w-px self-stretch bg-gray-200" />
          <div className="flex flex-col gap-1">
            <label
              className="relative flex h-8 w-10 cursor-pointer items-center justify-center rounded-md text-gray-700 hover:bg-gray-100"
              title="Border Color"
            >
              <BorderColorControlIcon color={color} />
              <input
                aria-label="Border Color"
                type="color"
                className="absolute inset-0 h-full w-full cursor-pointer opacity-0"
                value={color}
                onChange={(e) => onColorChange(e.target.value)}
              />
            </label>
            <div className="relative">
              <button
                type="button"
                className="flex h-8 w-10 items-center justify-center rounded-md text-gray-700 hover:bg-gray-100"
                title="Border Thickness"
                aria-label="Border Thickness"
                aria-haspopup="menu"
                aria-expanded={strokeMenuOpen}
                onClick={() => setStrokeMenuOpen((value) => !value)}
              >
                <div className="flex items-center gap-0.5">
                  <BorderThicknessIcon width={width} lineStyle={lineStyle} color={color} />
                  <ChevronDownIcon />
                </div>
              </button>
              {strokeMenuOpen ? (
                <div
                  role="menu"
                  aria-label="Border thickness options"
                  className="absolute right-0 top-full z-10 mt-1 w-[118px] rounded-md border border-gray-300 bg-white py-1 shadow-lg"
                >
                  {BORDER_STROKE_OPTIONS.map((option) => {
                    const selected = option.width === width && option.lineStyle === lineStyle;
                    return (
                      <button
                        key={option.value}
                        type="button"
                        role="menuitemradio"
                        aria-checked={selected}
                        aria-label={option.label}
                        className="flex w-full items-center gap-2 px-3 py-1.5 text-left text-[12px] text-gray-700 hover:bg-gray-100"
                        onClick={() => {
                          onWidthChange(option.width);
                          onLineStyleChange(option.lineStyle);
                          setStrokeMenuOpen(false);
                        }}
                      >
                        <span className="w-3 shrink-0 text-[12px] text-gray-600" aria-hidden="true">
                          {selected ? "\u2713" : ""}
                        </span>
                        <BorderStrokePreview
                          color="#111827"
                          width={option.width}
                          lineStyle={option.lineStyle}
                          className="w-full"
                        />
                      </button>
                    );
                  })}
                </div>
              ) : null}
            </div>
          </div>
        </div>
      ) : null}
    </div>
  );
}

function BorderButtonIcon({
  color = DEFAULT_BORDER_COLOR,
  width = DEFAULT_BORDER_WIDTH,
}: {
  color?: string;
  width?: number;
}) {
  return <BorderPresetIcon preset="all" color={color} width={width} size={14} />;
}

function BorderColorControlIcon({ color }: { color: string }) {
  return (
    <span className="relative flex h-5 w-5 items-center justify-center">
      <svg width="14" height="14" viewBox="0 0 14 14" aria-hidden="true">
        <path
          d="M9.9 2.3 11.7 4.1 5 10.8 3.1 11 3.3 9.1 9.9 2.3Z"
          fill="none"
          stroke="currentColor"
          strokeWidth="1.1"
          strokeLinejoin="round"
        />
        <path d="M8.9 3.3 10.7 5.1" fill="none" stroke="currentColor" strokeWidth="1.1" strokeLinecap="round" />
      </svg>
      <span
        className="absolute bottom-0 h-[2.5px] w-4 rounded-full"
        style={{ backgroundColor: color }}
      />
    </span>
  );
}

function BorderStrokePreview({
  color,
  width,
  lineStyle,
  className = "",
}: {
  color: string;
  width: number;
  lineStyle: BorderLineStyle;
  className?: string;
}) {
  const stroke = `${width}px ${lineStyle} ${color}`;

  return (
    <span className={`relative block h-4 ${className}`.trim()}>
      <span
        className="absolute left-0 right-0 top-1/2 -translate-y-1/2"
        style={{ borderTop: stroke }}
      />
    </span>
  );
}

function BorderThicknessIcon({
  width,
  lineStyle,
  color,
}: {
  width: number;
  lineStyle: BorderLineStyle;
  color: string;
}) {
  return (
    <span className="flex h-4 w-4 items-center">
      <BorderStrokePreview color={color} width={width} lineStyle={lineStyle} className="w-4" />
    </span>
  );
}

function ChevronDownIcon() {
  return (
    <svg width="8" height="8" viewBox="0 0 8 8" aria-hidden="true">
      <path d="M1.5 2.5 4 5.5l2.5-3" fill="none" stroke="currentColor" strokeWidth="1.2" strokeLinecap="round" strokeLinejoin="round" />
    </svg>
  );
}

function BorderPresetIcon({
  preset,
  color = DEFAULT_BORDER_COLOR,
  width = DEFAULT_BORDER_WIDTH,
  size = 18,
}: {
  preset: BorderPreset;
  color?: string;
  width?: number;
  size?: number;
}) {
  const stroke = color;
  const strokeWidth = Math.min(width * 0.65 + 0.45, 2.4);
  const guideStroke = "#cbd5e1";

  const activeOuter = (
    <rect
      x="2.5"
      y="2.5"
      width="13"
      height="13"
      rx="1"
      fill="none"
      stroke={stroke}
      strokeWidth={strokeWidth}
      strokeLinejoin="round"
    />
  );
  const activeVertical = (
    <path d="M9 3v12" stroke={stroke} strokeWidth={strokeWidth} strokeLinecap="round" />
  );
  const activeHorizontal = (
    <path d="M3 9h12" stroke={stroke} strokeWidth={strokeWidth} strokeLinecap="round" />
  );

  return (
    <svg
      width={size}
      height={size}
      viewBox="0 0 18 18"
      aria-hidden="true"
      className="shrink-0"
    >
      <rect
        x="2.5"
        y="2.5"
        width="13"
        height="13"
        rx="1"
        fill="none"
        stroke={guideStroke}
        strokeWidth="1"
        strokeDasharray="1.3 1.3"
        strokeLinecap="round"
      />
      <path
        d="M9 3v12M3 9h12"
        fill="none"
        stroke={guideStroke}
        strokeWidth="1"
        strokeDasharray="1.3 1.3"
        strokeLinecap="round"
      />
      {preset === "all" ? activeOuter : null}
      {preset === "all" ? activeVertical : null}
      {preset === "all" ? activeHorizontal : null}
      {preset === "inner" ? activeVertical : null}
      {preset === "inner" ? activeHorizontal : null}
      {preset === "horizontal" ? activeHorizontal : null}
      {preset === "vertical" ? activeVertical : null}
      {preset === "outer" ? activeOuter : null}
      {preset === "left" ? (
        <path d="M3 3v12" stroke={stroke} strokeWidth={strokeWidth} strokeLinecap="round" />
      ) : null}
      {preset === "top" ? (
        <path d="M3 3h12" stroke={stroke} strokeWidth={strokeWidth} strokeLinecap="round" />
      ) : null}
      {preset === "bottom" ? (
        <path d="M3 15h12" stroke={stroke} strokeWidth={strokeWidth} strokeLinecap="round" />
      ) : null}
      {preset === "right" ? (
        <path d="M15 3v12" stroke={stroke} strokeWidth={strokeWidth} strokeLinecap="round" />
      ) : null}
    </svg>
  );
}
