import type {CellFormat, CellTextRun, CellTextRunFont} from "@msheet/core/types";
import {colorSpecsEqual, normalizeColorSpec, type ColorSpec} from "@msheet/core/colors";
import {XLSX_DEFAULT_FONT_FAMILY, XLSX_DEFAULT_FONT_SIZE, type XlsxCoreFontRecord, type XlsxCoreTextRun} from "@msheet/xlsx";
import type {WarningBag} from "./xlsx-codec-shared";

/** Non-empty rPr uses font 0; bare/empty rPr uses the cell font only before the first formatted run. */
export function importCellTextRuns(
  runs: readonly XlsxCoreTextRun[], value: string, cellFormat: CellFormat | undefined,
  defaultFont: XlsxCoreFontRecord | undefined, warnings: WarningBag, sheetName: string,
  sourceFont?: XlsxCoreFontRecord,
): readonly CellTextRun[] | undefined {
  if (runs.map(run => run.text).join("") !== value) {
    warnings.add("rich-text", "Rich text formatting was dropped where its text did not match the cell value.", sheetName);
    return undefined;
  }
  const base = {
    bold: defaultFont?.bold ?? false, italic: defaultFont?.italic ?? false,
    underline: defaultFont?.underline ?? false, strikethrough: defaultFont?.strikethrough ?? false,
    fontFamily: defaultFont?.family, fontSize: defaultFont?.size,
    textColor: normalizeColorSpec(defaultFont?.color ?? "#000000"),
  };
  // A selected font is complete: absent booleans mean off, even if font 0 is on.
  const cellFont = sourceFont === undefined ? cellFormat : {
    ...cellFormat, bold: sourceFont.bold ?? false, italic: sourceFont.italic ?? false,
    underline: sourceFont.underline ?? false, strikethrough: sourceFont.strikethrough ?? false,
  };
  const result: CellTextRun[] = [];
  let sawFormattedRun = false;
  for (const run of runs) {
    if (!run.text) continue;
    const raw = run.font ?? {};
    if (Object.values(raw).some(value => value !== undefined)) sawFormattedRun = true;
    let font: CellTextRunFont | undefined;
    if (sawFormattedRun) {
      if (raw.underline === "double" || raw.underline === "singleAccounting" || raw.underline === "doubleAccounting")
        warnings.add("rich-text", "Double and accounting underlines in rich text are imported as a single underline.", sheetName);
      if (raw.outline || raw.shadow || raw.condense || raw.extend)
        warnings.add("rich-text", "Outline, shadow, condense and extend effects in rich text are not preserved.", sheetName);
      const completed = {
        bold: raw.bold ?? base.bold, italic: raw.italic ?? base.italic,
        underline: raw.underline === undefined ? base.underline : raw.underline !== "none",
        strikethrough: raw.strikethrough ?? base.strikethrough,
        fontFamily: raw.family ?? base.fontFamily, fontSize: raw.size ?? base.fontSize,
        textColor: normalizeColorSpec(raw.color ?? base.textColor),
      };
      const overrides: CellTextRunFont = {};
      for (const key of ["bold", "italic", "underline", "strikethrough", "fontFamily", "fontSize", "textColor"] as const) {
        const excel = completed[key], cell = cellFont?.[key] ?? base[key];
        if (excel !== undefined && !(key === "textColor" ? colorSpecsEqual(excel as ColorSpec, cell as ColorSpec) : excel === cell))
          Object.assign(overrides, {[key]: excel});
      }
      if (raw.vertAlign === "superscript" || raw.vertAlign === "subscript") Object.assign(overrides, {vertAlign: raw.vertAlign});
      if (Object.keys(overrides).length) font = overrides;
    }
    // Adapter normal form matches native text runs, without entering runtime internals.
    const previous = result[result.length - 1];
    if (previous && JSON.stringify(previous.font) === JSON.stringify(font)) result[result.length - 1] = {...previous, text: previous.text + run.text};
    else result.push({text: run.text, ...(font === undefined ? {} : {font})});
  }
  return result.length === 0 || result.length === 1 && result[0].font === undefined ? undefined : result;
}

/** Keep leading fontless runs bare; after a fonted run, complete all runs against the registered cell XF font. */
export function exportCellTextRuns(runs: readonly CellTextRun[], font: XlsxCoreFontRecord | undefined, defaultFontColor: ColorSpec | undefined): readonly XlsxCoreTextRun[] {
  let sawFont = false;
  return runs.map(run => {
    if (run.font === undefined && !sawFont) return {text: run.text};
    sawFont = true;
    const own = run.font ?? {};
    return {text: run.text, font: {
      bold: own.bold ?? font?.bold ?? false,
      italic: own.italic ?? font?.italic ?? false,
      underline: (own.underline ?? font?.underline ?? false) ? "single" : "none",
      strikethrough: own.strikethrough ?? font?.strikethrough ?? false,
      size: own.fontSize ?? font?.size ?? XLSX_DEFAULT_FONT_SIZE,
      family: own.fontFamily ?? font?.family ?? XLSX_DEFAULT_FONT_FAMILY,
      color: own.textColor ?? font?.color ?? defaultFontColor ?? "#000000",
      ...(own.vertAlign === undefined ? {} : {vertAlign: own.vertAlign}),
    }};
  });
}
