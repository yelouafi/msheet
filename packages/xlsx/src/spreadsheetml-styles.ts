import {XLSX_DEFAULT_FONT_FAMILY, XLSX_DEFAULT_FONT_SIZE} from "./xlsx-core-records";
import {writeXstringXml as writeXml} from "./spreadsheetml-xstring";
import {readXstringAttribute} from "./spreadsheetml-xstring";
import {tokenizeXml} from "./spreadsheetml-xml";
import {colorSpecKey, normalizeColorSpec, COLOR_THEME_SLOTS, type ColorSpec} from "@msheet/color";
import type {XlsxCoreConcreteStyleRecord, XlsxCoreCustomTableStyleRecord} from "./xlsx-core-records";
import {
  type XmlElementNode,
  type XmlStartElementToken,
  type XmlWriteAttribute,
  type XmlWriteNode,
} from "@msheet/ooxml";
import {
  MAX_XLSX_CUSTOM_COLORS as MAX_DOCUMENT_CUSTOM_COLORS,
  normalizeXlsxColor as normalizeDocumentColor,
  normalizeXlsxCustomColors as normalizeDocumentCustomColors,
} from "./spreadsheet-primitives";
import type {
  XlsxCoreAlignmentRecord,
  XlsxCoreBorderRecord,
  XlsxCoreBorderSideRecord,
  XlsxCoreFontRecord,
  XlsxCoreStyleRecord,
} from "./xlsx-core-records";
import {
  resolveSpreadsheetMlColor,
  readSpreadsheetMlStyleColor,
  type SpreadsheetMlColorSpec,
  type SpreadsheetMlTheme,
} from "./spreadsheetml-theme";
import {
  XlsxWorkbookFormatError,
  type XlsxCompatibilityWarningCode,
} from "./xlsx-workbook";

const SPREADSHEETML_NAMESPACE =
  "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const STRICT_SPREADSHEETML_NAMESPACE =
  "http://purl.oclc.org/ooxml/spreadsheetml/main";

const BUILT_IN_NUMBER_FORMATS = new Map<number, string>([
  [0, "General"],
  [1, "0"],
  [2, "0.00"],
  [3, "#,##0"],
  [4, "#,##0.00"],
  [9, "0%"],
  [10, "0.00%"],
  [11, "0.00E+00"],
  [12, "# ?/?"],
  [13, "# ??/??"],
  [14, "m/d/yy"],
  [15, "d-mmm-yy"],
  [16, "d-mmm"],
  [17, "mmm-yy"],
  [18, "h:mm AM/PM"],
  [19, "h:mm:ss AM/PM"],
  [20, "h:mm"],
  [21, "h:mm:ss"],
  [22, "m/d/yy h:mm"],
  [37, "#,##0 ;(#,##0)"],
  [38, "#,##0 ;[Red](#,##0)"],
  [39, "#,##0.00;(#,##0.00)"],
  [40, "#,##0.00;[Red](#,##0.00)"],
  [45, "mm:ss"],
  [46, "[h]:mm:ss"],
  [47, "mm:ss.0"],
  [49, "@"],
]);
// A literal code cannot identify a locale-dependent built-in short date.
export const BUILT_IN_NUMBER_FORMAT_IDS: ReadonlyMap<string, number> = new Map(
  [...BUILT_IN_NUMBER_FORMATS]
    .filter(([id]) => id !== 14 && id !== 22)
    .map(([id, format]) => [format, id] as const),
);

export interface SpreadsheetMlNumberFormat {
  readonly numberFormat: string;
  readonly numberFormatId?: number;
}

function resolveNumberFormat(id: number, custom: ReadonlyMap<number, string>): SpreadsheetMlNumberFormat | undefined {
  const code = custom.get(id) ?? BUILT_IN_NUMBER_FORMATS.get(id);
  return code === undefined ? undefined : {
    numberFormat: code,
    ...(id !== 0 && id < 164 && !custom.has(id) ? {numberFormatId: id} : {}),
  };
}

const BORDER_STYLES = new Set([
  "dashDot",
  "dashDotDot",
  "dashed",
  "dotted",
  "double",
  "hair",
  "medium",
  "mediumDashDot",
  "mediumDashDotDot",
  "mediumDashed",
  "slantDashDot",
  "thick",
  "thin",
]);

export interface SpreadsheetMlStyleWarningSink {
  add(code: XlsxCompatibilityWarningCode, message: string, sheetName?: string): void;
}

/** Number formats referenced by parts such as PivotTable definitions. */
export function parseSpreadsheetMlNumberFormats(
  bytes?: Uint8Array,
): ReadonlyMap<number, SpreadsheetMlNumberFormat> {
  const custom = new Map<number, string>();
  const stack: ElementFrame[] = [];
  for (const token of bytes ? tokenizeXml(bytes) : []) {
    if (token.type === "end-element") {
      stack.pop();
      continue;
    }
    if (token.type !== "start-element") continue;
    const parent = stack[stack.length - 1];
    if (token.name.localName === "numFmt" && isParent(parent, "numFmts")) {
      const id = parseUnsignedInteger(attribute(token, "numFmtId"), "A number-format ID");
      const formatCode = attribute(token, "formatCode");
      if (id === undefined || formatCode === undefined) {
        return invalidFile("A custom number format is missing its ID or format code.");
      }
      custom.set(id, formatCode);
    }
    stack.push({ localName: token.name.localName, namespaceUri: token.name.namespaceUri });
  }
  return new Map([...new Set([...BUILT_IN_NUMBER_FORMATS.keys(), ...custom.keys()])]
    .map(id => [id, resolveNumberFormat(id, custom)!]));
}

interface ElementFrame {
  localName: string;
  namespaceUri: string | null;
}

interface MutableFill {
  patternType?: string;
  color?: SpreadsheetMlColorSpec;
  backgroundColor?: SpreadsheetMlColorSpec;
}

interface MutableBorderSide {
  style: string;
  color?: SpreadsheetMlColorSpec;
}

interface MutableBorder {
  top?: MutableBorderSide;
  right?: MutableBorderSide;
  bottom?: MutableBorderSide;
  left?: MutableBorderSide;
}

interface MutableFont {
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strikethrough?: boolean;
  family?: string;
  size?: number;
  color?: SpreadsheetMlColorSpec;
}

interface MutableXf {
  numFmtId?: number;
  fontId?: number;
  fillId?: number;
  borderId?: number;
  xfId?: number;
  applyNumberFormat?: boolean;
  applyFont?: boolean;
  applyFill?: boolean;
  applyBorder?: boolean;
  applyAlignment?: boolean;
  applyProtection?: boolean;
  alignment?: XlsxCoreAlignmentRecord;
  protection?: {
    locked: boolean;
    hiddenFormula: boolean;
  };
}

interface MutableDifferentialStyle {
  font?: MutableFont;
  fill?: MutableFill;
  border?: MutableBorder;
  alignment?: XlsxCoreAlignmentRecord;
  numberFormat?: string;
  numberFormatId?: number;
}

interface ResolvedXf {
  numFmtId: number;
  fontId: number;
  fillId: number;
  borderId: number;
  alignment?: XlsxCoreAlignmentRecord;
  protection: {
    locked: boolean;
    hiddenFormula: boolean;
  };
}

function invalidFile(message: string): never {
  throw new XlsxWorkbookFormatError("invalid-file", message);
}

function isSpreadsheetMlNamespace(namespaceUri: string | null): boolean {
  return namespaceUri === SPREADSHEETML_NAMESPACE
    || namespaceUri === STRICT_SPREADSHEETML_NAMESPACE;
}

function isParent(frame: ElementFrame | undefined, localName: string): boolean {
  return frame?.localName === localName && isSpreadsheetMlNamespace(frame.namespaceUri);
}

function attribute(token: XmlStartElementToken, localName: string): string | undefined {
  return readXstringAttribute(token, localName);
}

function parseBoolean(value: string | undefined, fallback: boolean): boolean {
  if (value === undefined) return fallback;
  if (value === "1" || value === "true") return true;
  if (value === "0" || value === "false") return false;
  return invalidFile(`SpreadsheetML contains an invalid boolean: ${JSON.stringify(value)}.`);
}

function parseUnsignedInteger(value: string | undefined, label: string): number {
  if (value === undefined || !/^[0-9]+$/.test(value)) {
    return invalidFile(`${label} must be an unsigned integer.`);
  }
  const parsed = Number(value);
  if (!Number.isSafeInteger(parsed)) return invalidFile(`${label} is outside the supported range.`);
  return parsed;
}

function parsePositiveNumber(value: string | undefined, label: string): number | undefined {
  if (value === undefined) return undefined;
  const parsed = Number(value);
  if (!Number.isFinite(parsed) || parsed <= 0) return invalidFile(`${label} must be positive.`);
  return parsed;
}

export function parseSpreadsheetMlColor(token: XmlStartElementToken): SpreadsheetMlColorSpec | undefined {
  const rgbText = attribute(token, "rgb");
  const rgb = rgbText?.trim() ?? "";
  if (rgbText !== undefined) {
    if (!/^[0-9a-f]{6}([0-9a-f]{2})?$/i.test(rgb)) {
      return invalidFile(`A cell style contains an invalid RGB color: ${JSON.stringify(rgb)}.`);
    }
  }
  const themeText = attribute(token, "theme");
  const indexedText = attribute(token, "indexed");
  const automaticText = attribute(token, "auto");
  const tintText = attribute(token, "tint");
  const sourceCount = Number(rgbText !== undefined)
    + Number(themeText !== undefined)
    + Number(indexedText !== undefined)
    + Number(automaticText !== undefined && parseBoolean(automaticText, false));
  if (sourceCount > 1) invalidFile("A cell style color defines multiple color sources.");
  let tint: number | undefined;
  if (tintText !== undefined) {
    tint = Number(tintText);
    if (!Number.isFinite(tint) || tint < -1 || tint > 1) {
      invalidFile("A cell style color tint must be between -1 and 1.");
    }
  }
  return sourceCount === 0 && tint === undefined
    ? undefined
    : {
        ...(rgb ? { rgb: `#${rgb.slice(-6).toLowerCase()}` } : {}),
        ...(themeText !== undefined
          ? { theme: parseUnsignedInteger(themeText, "A theme color index") }
          : {}),
        ...(indexedText !== undefined
          ? { indexed: parseUnsignedInteger(indexedText, "An indexed color index") }
          : {}),
        ...(automaticText !== undefined && parseBoolean(automaticText, false)
          ? { automatic: true }
          : {}),
        ...(tint !== undefined ? { tint } : {}),
      };
}

/**
 * Reads the workbook's MRU custom-color list from `styleSheet/colors`.
 * Legacy indexed colors remain codec-only inputs used to resolve linked MRU
 * entries; the durable workbook model owns only concrete RGB colors.
 */
export function parseSpreadsheetMlCustomColors(
  bytes: Uint8Array,
  warnings: SpreadsheetMlStyleWarningSink,
  theme?: SpreadsheetMlTheme,
): string[] {
  const stack: ElementFrame[] = [];
  const indexedColors: Array<string | undefined> = [];
  const customColorSpecs: Array<SpreadsheetMlColorSpec | undefined> = [];
  let rootSeen = false;
  let colorsSeen = false;
  let indexedColorsSeen = false;
  let mruColorsSeen = false;
  let indexedColorCount = 0;
  let mruColorCount = 0;

  for (const token of tokenizeXml(bytes)) {
    if (token.type === "end-element") {
      stack.pop();
      continue;
    }
    if (token.type !== "start-element") continue;
    const parent = stack[stack.length - 1];
    if (stack.length === 0) {
      if (
        rootSeen
        || token.name.localName !== "styleSheet"
        || !isSpreadsheetMlNamespace(token.name.namespaceUri)
      ) invalidFile("The styles part has an invalid root element.");
      rootSeen = true;
    } else if (isSpreadsheetMlNamespace(token.name.namespaceUri)) {
      if (token.name.localName === "colors" && isParent(parent, "styleSheet")) {
        if (colorsSeen) invalidFile("The styles part contains duplicate color collections.");
        colorsSeen = true;
      } else if (token.name.localName === "indexedColors" && isParent(parent, "colors")) {
        if (indexedColorsSeen) invalidFile("The styles part contains duplicate indexed-color palettes.");
        if (mruColorsSeen) invalidFile("The indexed-color palette must precede the custom-color palette.");
        indexedColorsSeen = true;
      } else if (token.name.localName === "mruColors" && isParent(parent, "colors")) {
        if (mruColorsSeen) invalidFile("The styles part contains duplicate custom-color palettes.");
        mruColorsSeen = true;
      } else if (token.name.localName === "rgbColor" && isParent(parent, "indexedColors")) {
        const color = parseSpreadsheetMlColor(token);
        if (!color?.rgb || color.theme !== undefined || color.indexed !== undefined || color.automatic) {
          invalidFile("A custom indexed palette entry must define an RGB color.");
        }
        indexedColors.push(color.rgb);
        indexedColorCount += 1;
      } else if (token.name.localName === "color" && isParent(parent, "mruColors")) {
        customColorSpecs.push(parseSpreadsheetMlColor(token));
        mruColorCount += 1;
      }
    }
    stack.push({ localName: token.name.localName, namespaceUri: token.name.namespaceUri });
  }

  if (!rootSeen) invalidFile("The styles part is empty.");
  if (indexedColorsSeen && indexedColorCount === 0) {
    invalidFile("The indexed-color palette must contain at least one color.");
  }
  if (mruColorsSeen && mruColorCount === 0) {
    invalidFile("The custom-color palette must contain at least one color.");
  }

  const colorWarnings: SpreadsheetMlStyleWarningSink = {
    add(_code, message) {
      warnings.add(
        "custom-colors",
        message.replace(/cell colors?/gi, "custom colors"),
      );
    },
  };
  const resolved = customColorSpecs.flatMap((color) => {
    if (!color) {
      warnings.add("custom-colors", "A custom color without a concrete source was dropped.");
      return [];
    }
    const value = resolveSpreadsheetMlColor(
      color,
      theme,
      indexedColors,
      colorWarnings,
    );
    return value ? [value] : [];
  });
  const normalized = normalizeDocumentCustomColors(resolved);
  if (normalized.length < resolved.length) {
    warnings.add(
      "custom-colors",
      `Duplicate or excess custom colors were normalized to the supported model's ${MAX_DOCUMENT_CUSTOM_COLORS}-color palette.`,
    );
  }
  return normalized;
}

function parseUnderline(
  value: string | undefined,
  warnings: SpreadsheetMlStyleWarningSink,
  warningCode: XlsxCompatibilityWarningCode,
  message: string,
): boolean {
  if (value === undefined || value === "single" || value === "1" || value === "true") {
    return true;
  }
  if (value === "none" || value === "0" || value === "false") return false;
  warnings.add(warningCode, message);
  return true;
}

function parseAlignment(
  token: XmlStartElementToken,
  warnings: SpreadsheetMlStyleWarningSink,
  warningCode: XlsxCompatibilityWarningCode = "unsupported-cell-style",
): XlsxCoreAlignmentRecord | undefined {
  const alignment: {
    horizontal?: XlsxCoreAlignmentRecord["horizontal"];
    vertical?: "top" | "middle" | "bottom";
    wrapText?: boolean;
    indent?: number;
  } = {};
  const horizontal = attribute(token, "horizontal");
  if (horizontal === "left" || horizontal === "center" || horizontal === "right" || horizontal === "centerContinuous") {
    alignment.horizontal = horizontal;
  } else if (horizontal) {
    warnings.add(warningCode, "Special horizontal alignment modes are approximated.");
  }
  const vertical = attribute(token, "vertical");
  if (vertical === "top" || vertical === "bottom") alignment.vertical = vertical;
  else if (vertical === "center" || vertical === "middle") alignment.vertical = "middle";
  else if (vertical) {
    warnings.add(warningCode, "Special vertical alignment modes are approximated.");
  }
  const wrapText = attribute(token, "wrapText");
  if (wrapText !== undefined) alignment.wrapText = parseBoolean(wrapText, false);
  const indentText = attribute(token, "indent");
  if (indentText !== undefined) {
    const indent = parseUnsignedInteger(indentText, "A cell alignment indent");
    alignment.indent = indent;
  }
  if (
    attribute(token, "textRotation") !== undefined
    || parseBoolean(attribute(token, "shrinkToFit"), false)
  ) {
    warnings.add(warningCode, "Text rotation and shrink-to-fit are not preserved.");
  }
  return Object.keys(alignment).length > 0 ? alignment : undefined;
}

function resolveStyle(
  xf: ResolvedXf,
  numberFormats: ReadonlyMap<number, string>,
  fonts: readonly XlsxCoreFontRecord[],
  fills: readonly (ColorSpec | undefined)[],
  borders: readonly XlsxCoreBorderRecord[],
  warnings: SpreadsheetMlStyleWarningSink,
): XlsxCoreStyleRecord {
  if (xf.fontId >= fonts.length || xf.fillId >= fills.length || xf.borderId >= borders.length) {
    return invalidFile("A cell format references a missing style component.");
  }
  const resolvedNumberFormat = resolveNumberFormat(xf.numFmtId, numberFormats);
  const numberFormat = resolvedNumberFormat?.numberFormat;
  if (xf.numFmtId !== 0 && numberFormat === undefined) {
    if (xf.numFmtId > 163) {
      return invalidFile(`A cell format references missing custom number format ${xf.numFmtId}.`);
    }
    warnings.add(
      "unsupported-cell-style",
      `Built-in number format ${xf.numFmtId} is locale-dependent and was not preserved.`,
    );
  }
  const font = xf.fontId === 0 ? undefined : fonts[xf.fontId];
  const fillColor = fills[xf.fillId];
  const border = borders[xf.borderId];
  return {
    ...(numberFormat && numberFormat !== "General" ? resolvedNumberFormat : {}),
    ...(font && Object.keys(font).length > 0 ? { font } : {}),
    ...(fillColor ? { fillColor } : {}),
    ...(border && Object.keys(border).length > 0 ? { border } : {}),
    ...(xf.alignment ? { alignment: xf.alignment } : {}),
    ...(xf.protection.locked !== true || xf.protection.hiddenFormula
      ? { protection: xf.protection }
      : {}),
  };
}

function componentId(
  value: number | undefined,
  apply: boolean | undefined,
  inherited: number,
): number {
  if (apply === false) return inherited;
  if (value !== undefined) return value;
  return apply === true ? 0 : inherited;
}

function resolveBaseXf(xf: MutableXf): ResolvedXf {
  return {
    numFmtId: xf.numFmtId ?? 0,
    fontId: xf.fontId ?? 0,
    fillId: xf.fillId ?? 0,
    borderId: xf.borderId ?? 0,
    ...(xf.alignment ? { alignment: xf.alignment } : {}),
    protection: xf.protection ?? { locked: true, hiddenFormula: false },
  };
}

function resolveCellXf(
  xf: MutableXf,
  styleXfs: readonly ResolvedXf[],
): ResolvedXf {
  const inherited = styleXfs[xf.xfId ?? 0]
    ?? (xf.xfId === undefined ? resolveBaseXf({}) : undefined);
  if (!inherited) invalidFile("A cell format references a missing base cell style.");
  const alignment = xf.applyAlignment === false
    ? inherited.alignment
    : xf.alignment ?? inherited.alignment;
  const protection = xf.applyProtection === false
    ? inherited.protection
    : xf.protection
      ?? (xf.applyProtection === true
        ? { locked: true, hiddenFormula: false }
        : inherited.protection);
  return {
    numFmtId: componentId(xf.numFmtId, xf.applyNumberFormat, inherited.numFmtId),
    fontId: componentId(xf.fontId, xf.applyFont, inherited.fontId),
    fillId: componentId(xf.fillId, xf.applyFill, inherited.fillId),
    borderId: componentId(xf.borderId, xf.applyBorder, inherited.borderId),
    ...(alignment ? { alignment } : {}),
    protection,
  };
}

export function parseSpreadsheetMlStyles(
  bytes: Uint8Array,
  warnings: SpreadsheetMlStyleWarningSink,
  theme?: SpreadsheetMlTheme,
  metadata?: {defaultFontColor?: ColorSpec; defaultFont?: XlsxCoreFontRecord; indexedColors?: readonly (string | undefined)[]; automaticFontStyleIndexes?: number[]; styleFonts?: readonly XlsxCoreFontRecord[]},
): XlsxCoreStyleRecord[] {
  const stack: ElementFrame[] = [];
  const numberFormats = new Map<number, string>();
  const mutableFonts: MutableFont[] = [];
  const mutableFills: MutableFill[] = [];
  const mutableBorders: MutableBorder[] = [];
  const styleXfs: MutableXf[] = [];
  const cellXfs: MutableXf[] = [];
  const indexedColors: Array<string | undefined> = [];
  let rootSeen = false;
  let currentFont: MutableFont | null = null;
  let currentFill: MutableFill | null = null;
  let currentBorder: MutableBorder | null = null;
  let currentBorderSide: keyof MutableBorder | null = null;
  let currentXf: MutableXf | null = null;
  let currentXfKind: "style" | "cell" | null = null;

  for (const token of tokenizeXml(bytes)) {
    if (token.type === "end-element") {
      const ended = stack.pop();
      if (isParent(ended, "font") && currentFont) {
        mutableFonts.push(currentFont);
        currentFont = null;
      } else if (isParent(ended, "fill") && currentFill) {
        if (
          currentFill.patternType
          && currentFill.patternType !== "none"
          && currentFill.patternType !== "gray125"
          && currentFill.patternType !== "solid"
        ) {
          warnings.add("unsupported-cell-style", "Gradient and patterned fills are not preserved.");
        }
        mutableFills.push(currentFill);
        currentFill = null;
      } else if (isParent(ended, "border") && currentBorder) {
        mutableBorders.push(currentBorder);
        currentBorder = null;
      } else if (
        ended
        && (ended.localName === "top" || ended.localName === "right" || ended.localName === "bottom" || ended.localName === "left")
        && isSpreadsheetMlNamespace(ended.namespaceUri)
      ) {
        currentBorderSide = null;
      } else if (isParent(ended, "xf") && currentXf) {
        if (currentXfKind === "style") styleXfs.push(currentXf);
        else if (currentXfKind === "cell") cellXfs.push(currentXf);
        currentXf = null;
        currentXfKind = null;
      }
      continue;
    }
    if (token.type !== "start-element") continue;
    const parent = stack[stack.length - 1];
    if (stack.length === 0) {
      if (
        rootSeen
        || token.name.localName !== "styleSheet"
        || !isSpreadsheetMlNamespace(token.name.namespaceUri)
      ) {
        invalidFile("The styles part has an invalid root element.");
      }
      rootSeen = true;
    } else if (isSpreadsheetMlNamespace(token.name.namespaceUri)) {
      if (token.name.localName === "numFmt" && isParent(parent, "numFmts")) {
        const id = parseUnsignedInteger(attribute(token, "numFmtId"), "A number-format ID");
        const format = attribute(token, "formatCode");
        if (!format) invalidFile("A custom number format is missing its format code.");
        if (numberFormats.has(id)) invalidFile("The styles part contains a duplicate number-format ID.");
        numberFormats.set(id, format);
      } else if (token.name.localName === "font" && isParent(parent, "fonts")) {
        currentFont = {};
      } else if (currentFont && isParent(parent, "font")) {
        if (token.name.localName === "b") currentFont.bold = parseBoolean(attribute(token, "val"), true);
        else if (token.name.localName === "i") currentFont.italic = parseBoolean(attribute(token, "val"), true);
        else if (token.name.localName === "strike") currentFont.strikethrough = parseBoolean(attribute(token, "val"), true);
        else if (token.name.localName === "u") {
          const value = attribute(token, "val");
          currentFont.underline = parseUnderline(
            value,
            warnings,
            "unsupported-cell-style",
            "Special underline variants are imported as a single underline.",
          );
        } else if (token.name.localName === "name") currentFont.family = attribute(token, "val");
        else if (token.name.localName === "sz") currentFont.size = parsePositiveNumber(attribute(token, "val"), "A font size");
        else if (token.name.localName === "color") {
          currentFont.color = parseSpreadsheetMlColor(token);
        }
      } else if (token.name.localName === "fill" && isParent(parent, "fills")) {
        currentFill = {};
      } else if (currentFill && token.name.localName === "patternFill" && isParent(parent, "fill")) {
        currentFill.patternType = attribute(token, "patternType");
      } else if (currentFill && token.name.localName === "fgColor" && isParent(parent, "patternFill")) {
        currentFill.color = parseSpreadsheetMlColor(token);
      } else if (currentFill && token.name.localName === "gradientFill") {
        warnings.add("unsupported-cell-style", "Gradient and patterned fills are not preserved.");
      } else if (token.name.localName === "border" && isParent(parent, "borders")) {
        currentBorder = {};
        if (
          parseBoolean(attribute(token, "diagonalUp"), false)
          || parseBoolean(attribute(token, "diagonalDown"), false)
        ) warnings.add("unsupported-cell-style", "Diagonal borders are not preserved.");
      } else if (
        currentBorder
        && (token.name.localName === "top" || token.name.localName === "right" || token.name.localName === "bottom" || token.name.localName === "left")
        && isParent(parent, "border")
      ) {
        currentBorderSide = token.name.localName;
        const style = attribute(token, "style");
        if (style) {
          if (!BORDER_STYLES.has(style)) warnings.add("unsupported-cell-style", "An unknown border style is approximated.");
          currentBorder[currentBorderSide] = { style };
        }
      } else if (
        currentBorder
        && currentBorderSide
        && token.name.localName === "color"
        && isParent(parent, currentBorderSide)
      ) {
        const side = currentBorder[currentBorderSide];
        if (side) {
          const color = parseSpreadsheetMlColor(token);
          if (color) currentBorder[currentBorderSide] = { ...side, color };
        }
      } else if (token.name.localName === "diagonal" && attribute(token, "style")) {
        warnings.add("unsupported-cell-style", "Diagonal borders are not preserved.");
      } else if (
        token.name.localName === "xf"
        && (isParent(parent, "cellStyleXfs") || isParent(parent, "cellXfs"))
      ) {
        currentXf = {
          ...(attribute(token, "numFmtId") !== undefined
            ? { numFmtId: parseUnsignedInteger(attribute(token, "numFmtId"), "A number-format ID") }
            : {}),
          ...(attribute(token, "fontId") !== undefined
            ? { fontId: parseUnsignedInteger(attribute(token, "fontId"), "A font ID") }
            : {}),
          ...(attribute(token, "fillId") !== undefined
            ? { fillId: parseUnsignedInteger(attribute(token, "fillId"), "A fill ID") }
            : {}),
          ...(attribute(token, "borderId") !== undefined
            ? { borderId: parseUnsignedInteger(attribute(token, "borderId"), "A border ID") }
            : {}),
          ...(attribute(token, "xfId") !== undefined
            ? { xfId: parseUnsignedInteger(attribute(token, "xfId"), "A base style ID") }
            : {}),
          ...(attribute(token, "applyNumberFormat") !== undefined
            ? { applyNumberFormat: parseBoolean(attribute(token, "applyNumberFormat"), false) }
            : {}),
          ...(attribute(token, "applyFont") !== undefined
            ? { applyFont: parseBoolean(attribute(token, "applyFont"), false) }
            : {}),
          ...(attribute(token, "applyFill") !== undefined
            ? { applyFill: parseBoolean(attribute(token, "applyFill"), false) }
            : {}),
          ...(attribute(token, "applyBorder") !== undefined
            ? { applyBorder: parseBoolean(attribute(token, "applyBorder"), false) }
            : {}),
          ...(attribute(token, "applyAlignment") !== undefined
            ? { applyAlignment: parseBoolean(attribute(token, "applyAlignment"), false) }
            : {}),
          ...(attribute(token, "applyProtection") !== undefined
            ? { applyProtection: parseBoolean(attribute(token, "applyProtection"), false) }
            : {}),
        };
        currentXfKind = isParent(parent, "cellStyleXfs") ? "style" : "cell";
      } else if (currentXf && token.name.localName === "alignment" && isParent(parent, "xf")) {
        currentXf.alignment = parseAlignment(token, warnings);
      } else if (
        currentXf
        && token.name.localName === "protection"
        && isParent(parent, "xf")
      ) {
        currentXf.protection = {
          locked: parseBoolean(attribute(token, "locked"), true),
          hiddenFormula: parseBoolean(attribute(token, "hidden"), false),
        };
      } else if (
        token.name.localName === "rgbColor"
        && isParent(parent, "indexedColors")
      ) {
        const color = parseSpreadsheetMlColor(token);
        if (!color?.rgb || color.theme !== undefined || color.indexed !== undefined || color.automatic) {
          invalidFile("A custom indexed palette entry must define an RGB color.");
        }
        indexedColors.push(color.rgb);
      }
    }
    stack.push({ localName: token.name.localName, namespaceUri: token.name.namespaceUri });
  }

  if (!rootSeen) invalidFile("The styles part is empty.");
  if (cellXfs.length === 0) invalidFile("The styles part does not define cell formats.");
  const fonts: XlsxCoreFontRecord[] = mutableFonts.map((font) => {
    const color = readSpreadsheetMlStyleColor(
      font.color,
      theme,
      indexedColors,
      warnings,
    );
    return {
      ...(font.bold ? { bold: true } : {}),
      ...(font.italic ? { italic: true } : {}),
      ...(font.underline ? { underline: true } : {}),
      ...(font.strikethrough ? { strikethrough: true } : {}),
      ...(font.family ? { family: font.family } : {}),
      ...(font.size !== undefined ? { size: font.size } : {}),
      ...(color ? { color } : {}),
    };
  });
  const fills = mutableFills.map((fill) => (
    fill.patternType === "solid"
      ? readSpreadsheetMlStyleColor(fill.color, theme, indexedColors, warnings)
      : undefined
  ));
  const borders: XlsxCoreBorderRecord[] = mutableBorders.map((border) => {
    const side = (value: MutableBorderSide | undefined): XlsxCoreBorderSideRecord | undefined => {
      if (!value) return undefined;
      const color = readSpreadsheetMlStyleColor(value.color, theme, indexedColors, warnings);
      return { style: value.style, ...(color ? { color } : {}) };
    };
    const top = side(border.top);
    const right = side(border.right);
    const bottom = side(border.bottom);
    const left = side(border.left);
    return {
      ...(top ? { top } : {}),
      ...(right ? { right } : {}),
      ...(bottom ? { bottom } : {}),
      ...(left ? { left } : {}),
    };
  });
  if (metadata) { metadata.defaultFont = fonts[0]; metadata.indexedColors = indexedColors; }
  if (metadata && fonts[0]?.color !== undefined) metadata.defaultFontColor = fonts[0].color;
  const resolvedStyleXfs = styleXfs.map(resolveBaseXf);
  const resolvedCellXfs = cellXfs.map(xf => resolveCellXf(xf, resolvedStyleXfs));
  if (metadata) metadata.styleFonts = resolvedCellXfs.map(xf => fonts[xf.fontId]);
  if (metadata) metadata.automaticFontStyleIndexes = resolvedCellXfs.flatMap((xf, index) => {
    const font = mutableFonts[xf.fontId];
    return xf.fontId !== 0 && font && (!font.color || font.color.automatic === true) ? [index] : [];
  });
  return resolvedCellXfs.map((xf) => resolveStyle(
    xf,
    numberFormats,
    fonts,
    fills,
    borders,
    warnings,
  ));
}

/**
 * Parses the direct formatting components in `styleSheet/dxfs`. Differential
 * styles deliberately do not inherit from cell style XFs, so keeping this as a
 * focused second pass makes that distinction explicit and keeps the ordinary
 * cell-style parser stable.
 */
export function parseSpreadsheetMlDifferentialStyles(
  bytes: Uint8Array,
  warnings: SpreadsheetMlStyleWarningSink,
  theme?: SpreadsheetMlTheme,
): XlsxCoreConcreteStyleRecord[] {
  const stack: ElementFrame[] = [];
  const mutableStyles: MutableDifferentialStyle[] = [];
  const indexedColors: Array<string | undefined> = [];
  let rootSeen = false;
  let declaredCount: number | undefined;
  let currentStyle: MutableDifferentialStyle | null = null;
  let currentFont: MutableFont | null = null;
  let currentFill: MutableFill | null = null;
  let currentBorder: MutableBorder | null = null;
  let currentBorderSide: keyof MutableBorder | null = null;

  for (const token of tokenizeXml(bytes)) {
    if (token.type === "end-element") {
      const ended = stack.pop();
      if (isParent(ended, "font") && currentStyle && currentFont) {
        currentStyle.font = currentFont;
        currentFont = null;
      } else if (isParent(ended, "fill") && currentStyle && currentFill) {
        if (
          currentFill.patternType
          && currentFill.patternType !== "none"
          && currentFill.patternType !== "solid"
        ) {
          warnings.add(
            "conditional-formats",
            "Patterned conditional-format fills are not preserved.",
          );
        }
        currentStyle.fill = currentFill;
        currentFill = null;
      } else if (isParent(ended, "border") && currentStyle && currentBorder) {
        currentStyle.border = currentBorder;
        currentBorder = null;
      } else if (
        ended
        && (ended.localName === "top" || ended.localName === "right" || ended.localName === "bottom" || ended.localName === "left")
        && isSpreadsheetMlNamespace(ended.namespaceUri)
      ) {
        currentBorderSide = null;
      } else if (isParent(ended, "dxf") && currentStyle) {
        mutableStyles.push(currentStyle);
        currentStyle = null;
      }
      continue;
    }
    if (token.type !== "start-element") continue;
    const parent = stack[stack.length - 1];
    if (stack.length === 0) {
      if (
        rootSeen
        || token.name.localName !== "styleSheet"
        || !isSpreadsheetMlNamespace(token.name.namespaceUri)
      ) {
        invalidFile("The styles part has an invalid root element.");
      }
      rootSeen = true;
    } else if (isSpreadsheetMlNamespace(token.name.namespaceUri)) {
      if (token.name.localName === "dxfs" && isParent(parent, "styleSheet")) {
        declaredCount = attribute(token, "count") === undefined
          ? undefined
          : parseUnsignedInteger(attribute(token, "count"), "The differential-style count");
      } else if (token.name.localName === "dxf" && isParent(parent, "dxfs")) {
        if (currentStyle) invalidFile("Differential styles must not be nested.");
        currentStyle = {};
      } else if (currentStyle && token.name.localName === "font" && isParent(parent, "dxf")) {
        currentFont = {};
      } else if (currentFont && isParent(parent, "font")) {
        if (token.name.localName === "b") currentFont.bold = parseBoolean(attribute(token, "val"), true);
        else if (token.name.localName === "i") currentFont.italic = parseBoolean(attribute(token, "val"), true);
        else if (token.name.localName === "strike") currentFont.strikethrough = parseBoolean(attribute(token, "val"), true);
        else if (token.name.localName === "u") {
          const value = attribute(token, "val");
          currentFont.underline = parseUnderline(
            value,
            warnings,
            "conditional-formats",
            "Special conditional-format underline variants are imported as a single underline.",
          );
        } else if (token.name.localName === "name") currentFont.family = attribute(token, "val");
        else if (token.name.localName === "sz") currentFont.size = parsePositiveNumber(attribute(token, "val"), "A differential font size");
        else if (token.name.localName === "color") currentFont.color = parseSpreadsheetMlColor(token);
        else if (token.name.localName === "vertAlign") {
          warnings.add("conditional-formats", "Conditional-format superscript and subscript are not preserved.");
        }
      } else if (currentStyle && token.name.localName === "numFmt" && isParent(parent, "dxf")) {
        const id = parseUnsignedInteger(attribute(token, "numFmtId"), "A differential number-format ID");
        if (id > 0 && id < 164 && BUILT_IN_NUMBER_FORMATS.has(id)) currentStyle.numberFormatId = id;
        const formatCode = attribute(token, "formatCode");
        if (!formatCode) invalidFile("A differential number format is missing its format code.");
        currentStyle.numberFormat = formatCode;
      } else if (currentStyle && token.name.localName === "fill" && isParent(parent, "dxf")) {
        currentFill = {};
      } else if (currentFill && token.name.localName === "patternFill" && isParent(parent, "fill")) {
        currentFill.patternType = attribute(token, "patternType");
      } else if (currentFill && token.name.localName === "fgColor" && isParent(parent, "patternFill")) {
        currentFill.color = parseSpreadsheetMlColor(token);
      } else if (currentFill && token.name.localName === "bgColor" && isParent(parent, "patternFill")) {
        currentFill.backgroundColor = parseSpreadsheetMlColor(token);
      } else if (currentFill && token.name.localName === "gradientFill") {
        warnings.add("conditional-formats", "Gradient conditional-format fills are not preserved.");
      } else if (currentStyle && token.name.localName === "alignment" && isParent(parent, "dxf")) {
        currentStyle.alignment = parseAlignment(token, warnings, "conditional-formats");
      } else if (currentStyle && token.name.localName === "border" && isParent(parent, "dxf")) {
        currentBorder = {};
        if (
          parseBoolean(attribute(token, "diagonalUp"), false)
          || parseBoolean(attribute(token, "diagonalDown"), false)
        ) {
          warnings.add("conditional-formats", "Diagonal conditional-format borders are not preserved.");
        }
      } else if (
        currentBorder
        && (token.name.localName === "top" || token.name.localName === "right" || token.name.localName === "bottom" || token.name.localName === "left")
        && isParent(parent, "border")
      ) {
        currentBorderSide = token.name.localName;
        const style = attribute(token, "style");
        if (style) {
          if (!BORDER_STYLES.has(style)) {
            warnings.add("conditional-formats", "An unknown conditional-format border style is approximated.");
          }
          currentBorder[currentBorderSide] = { style };
        }
      } else if (
        currentBorder
        && currentBorderSide
        && token.name.localName === "color"
        && isParent(parent, currentBorderSide)
      ) {
        const side = currentBorder[currentBorderSide];
        if (side) {
          const color = parseSpreadsheetMlColor(token);
          if (color) currentBorder[currentBorderSide] = { ...side, color };
        }
      } else if (currentStyle && token.name.localName === "protection" && isParent(parent, "dxf")) {
        warnings.add("conditional-formats", "Conditional-format protection settings are not preserved.");
      } else if (token.name.localName === "rgbColor" && isParent(parent, "indexedColors")) {
        const color = parseSpreadsheetMlColor(token);
        if (!color?.rgb || color.theme !== undefined || color.indexed !== undefined || color.automatic) {
          invalidFile("A custom indexed palette entry must define an RGB color.");
        }
        indexedColors.push(color.rgb);
      }
    }
    stack.push({ localName: token.name.localName, namespaceUri: token.name.namespaceUri });
  }

  if (!rootSeen) invalidFile("The styles part is empty.");
  if (declaredCount !== undefined && declaredCount !== mutableStyles.length) {
    invalidFile("The differential-style count does not match the number of dxf records.");
  }
  const colorWarnings: SpreadsheetMlStyleWarningSink = {
    add(_code, message) {
      warnings.add(
        "conditional-formats",
        message.replace(/cell colors?/gi, "conditional-format colors"),
      );
    },
  };
  const resolveColor = (color: SpreadsheetMlColorSpec | undefined) => (
    resolveSpreadsheetMlColor(color, theme, indexedColors, colorWarnings)
  );
  const resolveBorder = (border: MutableBorder | undefined): NonNullable<XlsxCoreConcreteStyleRecord["border"]> | undefined => {
    if (!border) return undefined;
    const side = (value: MutableBorderSide | undefined): NonNullable<NonNullable<XlsxCoreConcreteStyleRecord["border"]>["top"]> | undefined => {
      if (!value) return undefined;
      const color = resolveColor(value.color);
      return { style: value.style, ...(color ? { color } : {}) };
    };
    const top = side(border.top);
    const right = side(border.right);
    const bottom = side(border.bottom);
    const left = side(border.left);
    const result: NonNullable<XlsxCoreConcreteStyleRecord["border"]> = {
      ...(top ? { top } : {}),
      ...(right ? { right } : {}),
      ...(bottom ? { bottom } : {}),
      ...(left ? { left } : {}),
    };
    return Object.keys(result).length > 0 ? result : undefined;
  };
  return mutableStyles.map((style) => {
    const fontColor = resolveColor(style.font?.color);
    const font: XlsxCoreConcreteStyleRecord["font"] = style.font
      ? {
          ...(style.font.bold !== undefined ? { bold: style.font.bold } : {}),
          ...(style.font.italic !== undefined ? { italic: style.font.italic } : {}),
          ...(style.font.underline !== undefined ? { underline: style.font.underline } : {}),
          ...(style.font.strikethrough !== undefined
            ? { strikethrough: style.font.strikethrough }
            : {}),
          ...(style.font.family ? { family: style.font.family } : {}),
          ...(style.font.size !== undefined ? { size: style.font.size } : {}),
          ...(fontColor ? { color: fontColor } : {}),
        }
      : undefined;
    const fillSource = style.fill?.patternType === "solid"
      ? style.fill.color ?? style.fill.backgroundColor
      : undefined;
    if (
      style.fill
      && style.fill.patternType === undefined
      && (style.fill.color || style.fill.backgroundColor)
    ) {
      warnings.add(
        "conditional-formats",
        "A conditional-format fill without a solid pattern is not preserved.",
      );
    }
    const fillColor = resolveColor(fillSource);
    const border = resolveBorder(style.border);
    return {
      ...(style.numberFormat && style.numberFormat !== "General"
        ? { numberFormat: style.numberFormat, ...(style.numberFormatId !== undefined ? {numberFormatId: style.numberFormatId} : {}) }
        : {}),
      ...(font && Object.keys(font).length > 0 ? { font } : {}),
      ...(fillColor ? { fillColor } : {}),
      ...(style.alignment ? { alignment: style.alignment } : {}),
      ...(border ? { border } : {}),
    };
  });
}

function element(
  localName: string,
  attributes: readonly XmlWriteAttribute[] = [],
  children: readonly XmlWriteNode[] = [],
): XmlElementNode {
  return {
    type: "element",
    name: { localName, namespaceUri: SPREADSHEETML_NAMESPACE },
    ...(attributes.length > 0 ? { attributes } : {}),
    ...(children.length > 0 ? { children } : {}),
  };
}

function plainAttribute(localName: string, value: string): XmlWriteAttribute {
  return { name: { localName }, value };
}

export function colorElement(localName: string, input: ColorSpec): XmlElementNode {
  let color: ColorSpec;
  try { color = normalizeColorSpec(input); }
  catch { return invalidFile(`A style color is invalid: ${JSON.stringify(input)}.`); }
  return element(localName, typeof color === "string"
    ? [plainAttribute("rgb", `FF${color.slice(1).toUpperCase()}`)]
    : [plainAttribute("theme", String(COLOR_THEME_SLOTS.indexOf(color.slot))),
       ...(color.tint ? [plainAttribute("tint", String(color.tint))] : [])]);
}

/** Shared color keys canonicalize equivalent specs without conflating RGB twins. */
function styleKey(value: unknown): string {
  return JSON.stringify(value, (key, item) => (key === "color" || key === "fillColor") && item !== undefined ? colorSpecKey(item) : item);
}

function componentIndex<T>(
  value: T,
  values: T[],
  indexByKey: Map<string, number>,
): number {
  const key = styleKey(value);
  const existing = indexByKey.get(key);
  if (existing !== undefined) return existing;
  const index = values.length;
  values.push(value);
  indexByKey.set(key, index);
  return index;
}

function writeFont(font: XlsxCoreFontRecord, isDefault: boolean): XmlElementNode {
  if (isDefault) {
    return element("font", [], [
      element("sz", [plainAttribute("val", String(XLSX_DEFAULT_FONT_SIZE))]),
      colorElement("color", font.color ?? "#000000"),
      element("name", [plainAttribute("val", XLSX_DEFAULT_FONT_FAMILY)]),
      element("family", [plainAttribute("val", "2")]),
      element("scheme", [plainAttribute("val", "minor")]),
    ]);
  }
  return element("font", [], [
    ...(font.bold ? [element("b")] : []),
    ...(font.italic ? [element("i")] : []),
    ...(font.strikethrough ? [element("strike")] : []),
    ...(font.underline ? [element("u")] : []),
    ...(font.size !== undefined ? [element("sz", [plainAttribute("val", String(font.size))])] : []),
    ...(font.color ? [colorElement("color", font.color)] : []),
    ...(font.family ? [element("name", [plainAttribute("val", font.family)])] : []),
  ]);
}

function writeDifferentialBoolean(
  localName: string,
  value: boolean | undefined,
): XmlElementNode[] {
  return value === undefined
    ? []
    : [element(localName, [plainAttribute("val", value ? "1" : "0")])];
}

function writeDifferentialFont(font: NonNullable<XlsxCoreConcreteStyleRecord["font"]>): XmlElementNode {
  return element("font", [], [
    ...writeDifferentialBoolean("b", font.bold),
    ...writeDifferentialBoolean("i", font.italic),
    ...writeDifferentialBoolean("strike", font.strikethrough),
    ...(font.underline === undefined
      ? []
      : [element("u", [plainAttribute("val", font.underline ? "single" : "none")])]),
    ...(font.size !== undefined ? [element("sz", [plainAttribute("val", String(font.size))])] : []),
    ...(font.color ? [colorElement("color", font.color)] : []),
    ...(font.family ? [element("name", [plainAttribute("val", font.family)])] : []),
  ]);
}

function writeBorderSide(
  localName: string,
  side: XlsxCoreBorderSideRecord | undefined,
): XmlElementNode {
  if (!side) return element(localName);
  if (!BORDER_STYLES.has(side.style)) {
    invalidFile(`A border style is invalid: ${JSON.stringify(side.style)}.`);
  }
  return element(localName, [plainAttribute("style", side.style)], [
    ...(side.color ? [colorElement("color", side.color)] : []),
  ]);
}

function writeBorder(border: XlsxCoreBorderRecord): XmlElementNode {
  return element("border", [], [
    writeBorderSide("left", border.left),
    writeBorderSide("right", border.right),
    writeBorderSide("top", border.top),
    writeBorderSide("bottom", border.bottom),
    element("diagonal"),
  ]);
}

function writeAlignment(alignment: XlsxCoreAlignmentRecord): XmlElementNode {
  return element("alignment", [
    ...(alignment.horizontal ? [plainAttribute("horizontal", alignment.horizontal)] : []),
    ...(alignment.vertical
      ? [plainAttribute("vertical", alignment.vertical === "middle" ? "center" : alignment.vertical)]
      : []),
    ...(alignment.wrapText !== undefined
      ? [plainAttribute("wrapText", alignment.wrapText ? "1" : "0")]
      : []),
    ...(alignment.indent !== undefined ? [plainAttribute("indent", String(alignment.indent))] : []),
  ]);
}

function writeProtection(
  protection: NonNullable<XlsxCoreStyleRecord["protection"]>,
): XmlElementNode {
  if (
    typeof protection.locked !== "boolean"
    || typeof protection.hiddenFormula !== "boolean"
  ) invalidFile("A cell-protection style is invalid.");
  return element("protection", [
    plainAttribute("locked", protection.locked ? "1" : "0"),
    plainAttribute("hidden", protection.hiddenFormula ? "1" : "0"),
  ]);
}

function writeDifferentialStyle(
  style: XlsxCoreConcreteStyleRecord,
  index: number,
  customNumberFormatCount: number,
): XmlElementNode {
  if (style.numberFormatId !== undefined && (
    !Number.isInteger(style.numberFormatId)
    || style.numberFormatId < 1
    || style.numberFormatId > 163
    || !BUILT_IN_NUMBER_FORMATS.has(style.numberFormatId)
  )) {
    invalidFile("A differential style number-format ID must identify a supported built-in format.");
  }
  let numberFormatId: number | undefined;
  if (style.numberFormat && style.numberFormat !== "General") {
    numberFormatId = style.numberFormatId ?? BUILT_IN_NUMBER_FORMAT_IDS.get(style.numberFormat)
      ?? 164 + customNumberFormatCount + index;
  }
  return element("dxf", [], [
    ...(style.font ? [writeDifferentialFont(style.font)] : []),
    ...(numberFormatId !== undefined && style.numberFormat
      ? [element("numFmt", [
          plainAttribute("numFmtId", String(numberFormatId)),
          plainAttribute("formatCode", style.numberFormat),
        ])]
      : []),
    ...(style.fillColor
      ? [element("fill", [], [element("patternFill", [plainAttribute("patternType", "solid")], [
          colorElement("fgColor", style.fillColor),
          colorElement("bgColor", style.fillColor),
        ])])]
      : []),
    ...(style.alignment ? [writeAlignment(style.alignment)] : []),
    ...(style.border ? [writeBorder(style.border)] : []),
  ]);
}

export function writeSpreadsheetMlStyles(
  styles: readonly XlsxCoreStyleRecord[],
  differentialStyles: readonly XlsxCoreConcreteStyleRecord[] = [],
  customColors: readonly string[] = [],
  defaultFontColor: ColorSpec = "#000000",
  customTableStyles: readonly XlsxCoreCustomTableStyleRecord[] = [],
): Uint8Array {
  if (styles.length === 0) invalidFile("The core workbook must define at least one cell style.");
  if (differentialStyles.some((style) => style.protection !== undefined)) {
    invalidFile("Conditional-format protection styles are not supported by the core codec.");
  }
  if (customColors.length > MAX_DOCUMENT_CUSTOM_COLORS) {
    invalidFile(`The core workbook custom-color palette exceeds ${MAX_DOCUMENT_CUSTOM_COLORS} colors.`);
  }
  const normalizedCustomColorsSeen = new Set<string>();
  const normalizedCustomColors = customColors.map((color) => {
    const normalized = normalizeDocumentColor(color);
    if (!normalized || normalized !== color || normalizedCustomColorsSeen.has(normalized)) {
      invalidFile("The core workbook custom-color palette must contain unique normalized RGB colors.");
    }
    normalizedCustomColorsSeen.add(normalized);
    return normalized;
  });

  const fonts: XlsxCoreFontRecord[] = [{}];
  const fontIndexes = new Map([[styleKey({}), 0]]);
  const fills: Array<ColorSpec | undefined> = [undefined, undefined];
  const fillIndexes = new Map<string, number>();
  const borders: XlsxCoreBorderRecord[] = [{}];
  const borderIndexes = new Map([[styleKey({}), 0]]);
  const customNumberFormats: string[] = [];
  const customNumberFormatIds = new Map<string, number>();

  const cellXfs = styles.map((style) => {
    const fontId = style.font
      ? componentIndex(style.font, fonts, fontIndexes)
      : 0;
    let fillId = 0;
    if (style.fillColor) {
      const key = colorSpecKey(style.fillColor);
      const existing = fillIndexes.get(key);
      if (existing !== undefined) fillId = existing;
      else {
        fillId = fills.length;
        fills.push(style.fillColor);
        fillIndexes.set(key, fillId);
      }
    }
    const borderId = style.border
      ? componentIndex(style.border, borders, borderIndexes)
      : 0;
    if (style.numberFormatId !== undefined && (
      !Number.isInteger(style.numberFormatId)
      || style.numberFormatId < 1
      || style.numberFormatId > 163
      || !BUILT_IN_NUMBER_FORMATS.has(style.numberFormatId)
    )) {
      invalidFile("A cell style number-format ID must identify a supported built-in format.");
    }
    let numFmtId = style.numberFormatId ?? 0;
    if (style.numberFormatId === undefined && style.numberFormat && style.numberFormat !== "General") {
      const builtIn = BUILT_IN_NUMBER_FORMAT_IDS.get(style.numberFormat);
      if (builtIn !== undefined) numFmtId = builtIn;
      else {
        const existing = customNumberFormatIds.get(style.numberFormat);
        if (existing !== undefined) numFmtId = existing;
        else {
          numFmtId = 164 + customNumberFormats.length;
          customNumberFormats.push(style.numberFormat);
          customNumberFormatIds.set(style.numberFormat, numFmtId);
        }
      }
    }
    return element("xf", [
      plainAttribute("numFmtId", String(numFmtId)),
      plainAttribute("fontId", String(fontId)),
      plainAttribute("fillId", String(fillId)),
      plainAttribute("borderId", String(borderId)),
      plainAttribute("xfId", "0"),
      ...(numFmtId !== 0 ? [plainAttribute("applyNumberFormat", "1")] : []),
      ...(fontId !== 0 ? [plainAttribute("applyFont", "1")] : []),
      ...(fillId !== 0 ? [plainAttribute("applyFill", "1")] : []),
      ...(borderId !== 0 ? [plainAttribute("applyBorder", "1")] : []),
      ...(style.alignment ? [plainAttribute("applyAlignment", "1")] : []),
      ...(style.protection ? [plainAttribute("applyProtection", "1")] : []),
    ], [
      ...(style.alignment ? [writeAlignment(style.alignment)] : []),
      ...(style.protection ? [writeProtection(style.protection)] : []),
    ]);
  });

  return writeXml(element("styleSheet", [], [
    ...(customNumberFormats.length > 0
      ? [element("numFmts", [plainAttribute("count", String(customNumberFormats.length))],
          customNumberFormats.map((format, index) => element("numFmt", [
            plainAttribute("numFmtId", String(164 + index)),
            plainAttribute("formatCode", format),
          ])))]
      : []),
    element("fonts", [plainAttribute("count", String(fonts.length))],
      fonts.map((font, index) => writeFont(index === 0 ? {...font, color: defaultFontColor} : font, index === 0))),
    element("fills", [plainAttribute("count", String(fills.length))], fills.map((color, index) => (
      element("fill", [], [element("patternFill", [
        plainAttribute("patternType", index === 1 ? "gray125" : color ? "solid" : "none"),
      ], color ? [colorElement("fgColor", color), colorElement("bgColor", color)] : [])])
    ))),
    element("borders", [plainAttribute("count", String(borders.length))], borders.map(writeBorder)),
    element("cellStyleXfs", [plainAttribute("count", "1")], [
      element("xf", [
        plainAttribute("numFmtId", "0"),
        plainAttribute("fontId", "0"),
        plainAttribute("fillId", "0"),
        plainAttribute("borderId", "0"),
      ]),
    ]),
    element("cellXfs", [plainAttribute("count", String(cellXfs.length))], cellXfs),
    element("cellStyles", [plainAttribute("count", "1")], [
      element("cellStyle", [
        plainAttribute("name", "Normal"),
        plainAttribute("xfId", "0"),
        plainAttribute("builtinId", "0"),
      ]),
    ]),
    element("dxfs", [plainAttribute("count", String(differentialStyles.length))],
      differentialStyles.map((style, index) => (
        writeDifferentialStyle(style, index, customNumberFormats.length)
      ))),
    element("tableStyles", [
      plainAttribute("count", String(customTableStyles.length)),
      plainAttribute("defaultPivotStyle", "PivotStyleLight16"),
    ], customTableStyles.map(style => element("tableStyle", [plainAttribute("name", style.name),
      plainAttribute("pivot", style.pivot ? "1" : "0"), plainAttribute("table", style.table ? "1" : "0"), plainAttribute("count", String(style.elements.length))],
      style.elements.map(item => {
        if (item.differentialStyleIndex !== undefined && (!Number.isSafeInteger(item.differentialStyleIndex) || item.differentialStyleIndex < 0 || item.differentialStyleIndex >= differentialStyles.length))
          invalidFile("A custom table style references a missing differential style.");
        return element("tableStyleElement", [plainAttribute("type", item.type),
          ...(item.differentialStyleIndex === undefined ? [] : [plainAttribute("dxfId", String(item.differentialStyleIndex))]),
          ...(item.size === undefined ? [] : [plainAttribute("size", String(item.size))])]);
      })))),
    ...(normalizedCustomColors.length > 0
      ? [element("colors", [], [element(
          "mruColors",
          [],
          normalizedCustomColors.map((color) => colorElement("color", color)),
        )])]
      : []),
  ]));
}

/** Generic custom style definitions; their interpretation belongs to consumers. */
export function parseSpreadsheetMlCustomTableStyles(bytes: Uint8Array, dxfCount: number): XlsxCoreCustomTableStyleRecord[] {
  const result: {name: string; pivot: boolean; table: boolean; elements: {type: string; differentialStyleIndex?: number; size?: number}[]}[] = [];
  const stack: ElementFrame[] = [];
  let current: typeof result[number] | undefined;
  for (const token of tokenizeXml(bytes)) {
    if (token.type === "end-element") {
      if (stack.pop()?.localName === "tableStyle") current = undefined;
      continue;
    }
    if (token.type !== "start-element") continue;
    const parent = stack[stack.length - 1];
    if (isSpreadsheetMlNamespace(token.name.namespaceUri)) {
      if (token.name.localName === "tableStyle" && isParent(parent, "tableStyles")) {
        const name = attribute(token, "name");
        if (!name || result.some(style => style.name === name)) invalidFile("Invalid or duplicate custom table style name.");
        current = {name, pivot: parseBoolean(attribute(token, "pivot"), true), table: parseBoolean(attribute(token, "table"), true), elements: []}; result.push(current);
      } else if (token.name.localName === "tableStyleElement" && isParent(parent, "tableStyle") && current) {
        const type = attribute(token, "type");
        const dxfId = attribute(token, "dxfId");
        const index = dxfId === undefined ? undefined : parseUnsignedInteger(dxfId, "A table-style differential style index");
        const size = attribute(token, "size");
        if (!type || (index !== undefined && index >= dxfCount) || current.elements.some(item => item.type === type)) invalidFile("Invalid custom table style element.");
        current.elements.push({type, ...(index === undefined ? {} : {differentialStyleIndex: index}), ...(size === undefined ? {} : {size: parseUnsignedInteger(size, "A table stripe size")})});
      }
    }
    stack.push({localName: token.name.localName, namespaceUri: token.name.namespaceUri});
  }
  return result;
}
