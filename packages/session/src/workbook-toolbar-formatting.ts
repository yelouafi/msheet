import { ownData } from "@msheet/core/owned-data";
import { resolveMergeAnchor } from "@msheet/core/merges";
import { coordToLabel } from "@msheet/core/cell-address";
import { DEFAULT_CELL_FONT_SIZE, DEFAULT_CELL_HYPERLINK_TEXT_COLOR, MIN_CELL_FONT_SIZE, MAX_CELL_FONT_SIZE } from "@msheet/core/cell-format";
import { resolveCurrencySymbol } from "@msheet/core/locale-settings";
import { resolveNumericSeparators } from "@msheet/core/numeric";
import { buildCurrencyDisplayFormat, DISPLAY_FORMAT_PERCENT } from "@msheet/formula/display-format";
import type { CellFormattingPatch } from "@msheet/workbook-runtime";
import type { WorkbookSessionSnapshot } from "./workbook-session";
import { SpreadsheetError } from "@msheet/core/errors";
import { DEFAULT_CUSTOM_FORMAT_PREVIEW_CELL, formatDisplayFormatPreview } from "./display-format-menu";
import {getWorkbookColorPickerReadModel} from "./workbook-color-picker";

/** A draft format never mutates the selected cell or creates history. */
export function getWorkbookNumberFormatPreviewReadModel(snapshot: WorkbookSessionSnapshot, pattern: string) {
  const {workbook, selection, activeSheetId} = snapshot;
  const anchor = resolveMergeAnchor(workbook.sheet(activeSheetId), selection.activeCell);
  const stored = workbook.cell(activeSheetId, anchor);
  const source = stored && stored.input.trim() !== "" ? stored : undefined;
  const value = source?.value;
  const cell = source ? {input: source.input,
    value: value && typeof value === "object" && value.kind === "error" ? new SpreadsheetError(value.type, value.message) : value ?? null}
    : DEFAULT_CUSTOM_FORMAT_PREVIEW_CELL;
  const settings = workbook.settings, separators = resolveNumericSeparators(settings);
  return ownData({sourceLabel: source ? coordToLabel(anchor) : undefined, input: cell.input,
    display: formatDisplayFormatPreview(cell, pattern, settings.locale, settings.dateOrderPreference,
      separators.decimalSeparator, separators.thousandsSeparator, settings.functionLanguage)});
}

/** Formatting meaning from one captured version. Relative commands remain
 * relative until session dispatch, so queued toggles and decimal steps compose. */
export function getWorkbookToolbarFormattingReadModel(snapshot: WorkbookSessionSnapshot) {
  const {workbook, selection, activeSheetId} = snapshot;
  const sheet = workbook.sheet(activeSheetId), anchor = resolveMergeAnchor(sheet, selection.activeCell);
  const activeCellData = workbook.cell(activeSheetId, anchor), activeCellFormat = activeCellData?.format;
  const settings = workbook.settings, protection = sheet.protection;
  const enabled = !snapshot.editing && (!protection || protection.permissions.formatCells);
  const command = (format: CellFormattingPatch) => ({kind: "session.formatSelection" as const, format});
  const resolvedCurrencySymbol = resolveCurrencySymbol(settings.locale, settings.currencySymbol);
  const currencyFormat = buildCurrencyDisplayFormat(resolvedCurrencySymbol);
  const currentDisplayFormat = activeCellFormat?.displayFormat, currentFontSize = activeCellFormat?.fontSize ?? DEFAULT_CELL_FONT_SIZE;
  const hyperlink = !!activeCellData?.hyperlink || activeCellData?.formulaHyperlinkTarget !== undefined;
  const colorPickers = {
    textColor: getWorkbookColorPickerReadModel(workbook.colorTheme,
      activeCellFormat?.textColor ?? (hyperlink ? DEFAULT_CELL_HYPERLINK_TEXT_COLOR : workbook.defaultTextColor ?? "#000000"),
      activeCellFormat?.textColor !== undefined, hyperlink ? "hyperlink" : "default"),
    bgColor: getWorkbookColorPickerReadModel(workbook.colorTheme, activeCellFormat?.bgColor, activeCellFormat?.bgColor !== undefined),
  };
  return ownData({
    activeCellFormat, colorPickers, colors: {
      textColor: colorPickers.textColor.preview,
      bgColor: colorPickers.bgColor.preview,
    }, activeCellLabel: coordToLabel(selection.activeCell), enabled,
    currencySymbol: settings.currencySymbol, resolvedCurrencySymbol,
    currentDisplayFormat,
    numberFormatSettings: {locale: settings.locale, functionLanguage: settings.functionLanguage,
      currencySymbol: resolvedCurrencySymbol, dateOrderPreference: settings.dateOrderPreference,
      ...resolveNumericSeparators(settings)},
    currentFontSize,
    fontSizeSteps: ([-1, 1] as const).map(delta => ({delta, enabled: enabled && (delta < 0 ? currentFontSize > MIN_CELL_FONT_SIZE : currentFontSize < MAX_CELL_FONT_SIZE),
      command: {kind: "session.stepFontSize" as const, delta}})),
    currentWrapStyle: activeCellFormat?.wrapStyle ?? "overflow",
    locale: settings.locale, dateOrderPreference: settings.dateOrderPreference,
    textStyles: (["bold", "italic", "underline", "strikethrough"] as const).map(style => ({style, enabled,
      active: !!activeCellFormat?.[style], command: {kind: "session.toggleTextStyle" as const, style}})),
    horizontalAligns: (["left", "center", "right"] as const).map(align => ({align, enabled,
      active: activeCellFormat?.align === align, command: command({align})})),
    verticalAligns: (["top", "middle", "bottom"] as const).map(verticalAlign => ({verticalAlign, enabled,
      active: activeCellFormat?.verticalAlign === verticalAlign, command: command({verticalAlign})})),
    wrapStyles: (["overflow", "wrap", "clip"] as const).map(wrapStyle => ({wrapStyle, enabled,
      active: (activeCellFormat?.wrapStyle ?? "overflow") === wrapStyle, command: command({wrapStyle})})),
    displayFormatShortcuts: [
      {id: "currency" as const, enabled, active: currentDisplayFormat === currencyFormat || currentDisplayFormat === buildCurrencyDisplayFormat(resolvedCurrencySymbol, true), command: command({displayFormat: currencyFormat})},
      {id: "percent" as const, enabled, active: currentDisplayFormat === DISPLAY_FORMAT_PERCENT, command: command({displayFormat: DISPLAY_FORMAT_PERCENT})},
      {id: "decreaseDecimalPlaces" as const, enabled, active: false, command: {kind: "session.stepDecimalPlaces" as const, delta: -1 as const}},
      {id: "increaseDecimalPlaces" as const, enabled, active: false, command: {kind: "session.stepDecimalPlaces" as const, delta: 1 as const}},
    ],
  });
}
