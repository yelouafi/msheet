import {readXstringAttribute, readXstringText} from "./spreadsheetml-xstring";
import {tokenizeXml} from "./spreadsheetml-xml";
import { colToLetter, labelToCoord } from "./spreadsheet-primitives";
import type {
  XlsxCoreDefinedNameRecord,
  XlsxCoreHeaderFooterField as WorksheetHeaderFooterField,
  XlsxCoreHeaderFooterSections as WorksheetHeaderFooterSections,
  XlsxCoreMergeRecord as SelectionRange,
  XlsxCorePrintMargins as PrintMargins,
  XlsxCorePrintPaperSize as PrintPaperSize,
  XlsxCorePrintScaling as PrintScaling,
  XlsxCorePrintSettingsRecord as WorksheetPrintSettings,
  XlsxCorePrintTitleRange as WorksheetPrintTitleRange,
  XlsxCoreWorksheetRecord,
} from "./xlsx-core-records";
import {
  type XmlElementNode,
  type XmlStartElementToken,
  type XmlWriteAttribute,
  type XmlWriteNode,
} from "@msheet/ooxml";
import {
  DEFAULT_XLSX_PRINT_SETTINGS as DEFAULT_WORKSHEET_PRINT_SETTINGS,
  normalizeXlsxPrintSettings as normalizeWorksheetPrintSettings,
} from "./xlsx-record-normalization";
import {
  XlsxWorkbookFormatError,
  type XlsxCompatibilityWarningCode,
} from "./xlsx-workbook";

const SPREADSHEETML_NAMESPACE =
  "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const STRICT_SPREADSHEETML_NAMESPACE =
  "http://purl.oclc.org/ooxml/spreadsheetml/main";
const MAX_XLSX_ROWS = 1_048_576;
const MAX_XLSX_COLUMNS = 16_384;
const MAX_PRINT_AREAS_PER_SHEET = 1_000;
const MAX_MANUAL_BREAKS_PER_AXIS = 10_000;
const MAX_HEADER_FOOTER_TEXT_LENGTH = 500;
const MM_PER_INCH = 25.4;

const PAPER_SIZE_IDS: Record<Extract<PrintPaperSize, { kind: "preset" }>["id"], number> = {
  letter: 1,
  legal: 5,
  tabloid: 3,
  a3: 8,
  a4: 9,
  a5: 11,
};

const PAPER_SIZE_BY_ID = new Map<number, Extract<PrintPaperSize, { kind: "preset" }>["id"]>(
  Object.entries(PAPER_SIZE_IDS).map(([name, id]) => (
    [id, name as Extract<PrintPaperSize, { kind: "preset" }>["id"]]
  )),
);

const MARGIN_PRESETS: Record<
  Extract<PrintMargins, { kind: "preset" }>["id"],
  { top: number; right: number; bottom: number; left: number }
> = {
  normal: { top: 0.75, right: 0.7, bottom: 0.75, left: 0.7 },
  narrow: { top: 0.75, right: 0.25, bottom: 0.75, left: 0.25 },
  wide: { top: 1, right: 1, bottom: 1, left: 1 },
};

const HEADER_FOOTER_FIELDS: Record<string, WorksheetHeaderFooterField["kind"]> = {
  "&P": "page-number",
  "&N": "page-count",
  "&F": "workbook-name",
  "&A": "sheet-name",
  "&D": "date",
  "&T": "time",
};

interface ElementFrame {
  localName: string;
  namespaceUri: string | null;
}

export interface SpreadsheetMlPrintWarningSink {
  add(code: XlsxCompatibilityWarningCode, message: string, sheetName?: string): void;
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
  return invalidFile(`A print-setting boolean is invalid: ${JSON.stringify(value)}.`);
}

function parseNumber(
  value: string | undefined,
  label: string,
  options: { minimum?: number; maximum?: number; integer?: boolean } = {},
): number | undefined {
  if (value === undefined) return undefined;
  const parsed = Number(value);
  if (
    !Number.isFinite(parsed)
    || (options.integer && !Number.isInteger(parsed))
    || (options.minimum !== undefined && parsed < options.minimum)
    || (options.maximum !== undefined && parsed > options.maximum)
  ) return invalidFile(`${label} is outside the supported range.`);
  return parsed;
}

function approximatelyEqual(left: number, right: number): boolean {
  return Math.abs(left - right) < 0.001;
}

function parseMargins(
  token: XmlStartElementToken,
  warnings: SpreadsheetMlPrintWarningSink,
  sheetName: string,
): PrintMargins {
  const left = parseNumber(attribute(token, "left"), "The left page margin", { minimum: 0 });
  const right = parseNumber(attribute(token, "right"), "The right page margin", { minimum: 0 });
  const top = parseNumber(attribute(token, "top"), "The top page margin", { minimum: 0 });
  const bottom = parseNumber(attribute(token, "bottom"), "The bottom page margin", { minimum: 0 });
  const header = parseNumber(attribute(token, "header"), "The header page margin", { minimum: 0 });
  const footer = parseNumber(attribute(token, "footer"), "The footer page margin", { minimum: 0 });
  if ([left, right, top, bottom, header, footer].some((value) => value === undefined)) {
    return invalidFile("A pageMargins element is missing a required margin.");
  }
  if (!approximatelyEqual(header!, 0.3) || !approximatelyEqual(footer!, 0.3)) {
    warnings.add(
      "print-settings",
      "Header and footer margin distances are not represented by the supported model.",
      sheetName,
    );
  }
  const preset = Object.entries(MARGIN_PRESETS).find(([, candidate]) => (
    approximatelyEqual(top!, candidate.top)
    && approximatelyEqual(right!, candidate.right)
    && approximatelyEqual(bottom!, candidate.bottom)
    && approximatelyEqual(left!, candidate.left)
  ));
  if (preset) {
    return {
      kind: "preset",
      id: preset[0] as Extract<PrintMargins, { kind: "preset" }>["id"],
    };
  }
  return {
    kind: "custom",
    topMm: Number((top! * MM_PER_INCH).toFixed(6)),
    rightMm: Number((right! * MM_PER_INCH).toFixed(6)),
    bottomMm: Number((bottom! * MM_PER_INCH).toFixed(6)),
    leftMm: Number((left! * MM_PER_INCH).toFixed(6)),
  };
}

function parsePositiveMeasure(value: string): number | null {
  const match = value.trim().match(/^(\d+(?:\.\d+)?)(mm|cm|in|pt|pc|pi)$/i);
  if (!match) return null;
  const amount = Number(match[1]);
  if (!Number.isFinite(amount) || amount <= 0) return null;
  switch (match[2]!.toLowerCase()) {
    case "mm": return amount;
    case "cm": return amount * 10;
    case "in": return amount * MM_PER_INCH;
    case "pt": return amount * MM_PER_INCH / 72;
    case "pc": return amount * MM_PER_INCH / 6;
    case "pi": return amount * MM_PER_INCH / 6;
    default: return null;
  }
}

function parsePaperSize(
  token: XmlStartElementToken,
  warnings: SpreadsheetMlPrintWarningSink,
  sheetName: string,
): PrintPaperSize {
  const widthText = attribute(token, "paperWidth");
  const heightText = attribute(token, "paperHeight");
  if (widthText !== undefined || heightText !== undefined) {
    const widthMm = widthText ? parsePositiveMeasure(widthText) : null;
    const heightMm = heightText ? parsePositiveMeasure(heightText) : null;
    if (widthMm !== null && heightMm !== null) {
      return { kind: "custom", widthMm, heightMm };
    }
    warnings.add(
      "print-settings",
      "Unsupported custom paper dimensions are imported as A4.",
      sheetName,
    );
    return { kind: "preset", id: "a4" };
  }
  const paperSize = parseNumber(attribute(token, "paperSize"), "The paper-size id", {
    minimum: 0,
    integer: true,
  });
  if (paperSize === undefined) return { kind: "preset", id: "a4" };
  const preset = PAPER_SIZE_BY_ID.get(paperSize);
  if (preset) return { kind: "preset", id: preset };
  warnings.add("print-settings", "Unsupported Excel paper sizes are imported as A4.", sheetName);
  return { kind: "preset", id: "a4" };
}

function parseHeaderFooterField(value: string): WorksheetHeaderFooterField | null {
  const fieldKind = HEADER_FOOTER_FIELDS[value];
  if (fieldKind) return { kind: fieldKind } as WorksheetHeaderFooterField;
  if (value.replace(/&&/g, "").includes("&")) return null;
  return { kind: "text", text: value.replace(/&&/g, "&") };
}

function parseHeaderFooterSections(
  value: string,
  warnings: SpreadsheetMlPrintWarningSink,
  sheetName: string,
): WorksheetHeaderFooterSections | undefined {
  if (!value) return undefined;
  const raw: Record<"left" | "center" | "right", string> = {
    left: "",
    center: "",
    right: "",
  };
  // Consume literal ampersand pairs before recognizing section markers. No
  // character is reserved as a sentinel: decoded Xstrings can contain any unit.
  const markers = [...value.matchAll(/&&|&([LCR])/g)].filter(match => match[1]);
  if (markers.length === 0) {
    raw.center = value;
  } else {
    if ((markers[0]?.index ?? 0) > 0) raw.center = value.slice(0, markers[0]!.index);
    markers.forEach((marker, index) => {
      const key = marker[1] === "L" ? "left" : marker[1] === "R" ? "right" : "center";
      const start = (marker.index ?? 0) + marker[0].length;
      const end = markers[index + 1]?.index ?? value.length;
      raw[key] = value.slice(start, end);
    });
  }
  const result: Partial<Record<"left" | "center" | "right", WorksheetHeaderFooterField>> = {};
  for (const key of ["left", "center", "right"] as const) {
    if (!raw[key]) continue;
    const field = parseHeaderFooterField(raw[key]);
    if (!field) {
      warnings.add(
        "print-settings",
        "Rich or composite header and footer fields are not imported.",
        sheetName,
      );
      continue;
    }
    if (field.kind === "text" && field.text.length > MAX_HEADER_FOOTER_TEXT_LENGTH) {
      warnings.add(
        "print-settings",
        "Overlong header and footer text is truncated to the durable limit.",
        sheetName,
      );
    }
    result[key] = field;
  }
  return Object.keys(result).length > 0 ? result : undefined;
}

export function parseSpreadsheetMlPrintSettings(
  bytes: Uint8Array,
  warnings: SpreadsheetMlPrintWarningSink,
  sheetName: string,
): WorksheetPrintSettings | undefined {
  const stack: ElementFrame[] = [];
  const seen = new Set<string>();
  const manualRowBreaks: number[] = [];
  const manualColumnBreaks: number[] = [];
  let printFeatureSeen = false;
  let fitToPage = false;
  let orientation: WorksheetPrintSettings["orientation"] = "portrait";
  let paperSize: PrintPaperSize = { ...DEFAULT_WORKSHEET_PRINT_SETTINGS.paperSize };
  let margins: PrintMargins = { ...DEFAULT_WORKSHEET_PRINT_SETTINGS.margins };
  let scaling: PrintScaling = { kind: "actual" };
  let printGridlines = false;
  let printHeadings = false;
  let pageScale: number | undefined;
  let fitToWidth: number | undefined;
  let fitToHeight: number | undefined;
  let oddHeader = "";
  let oddFooter = "";
  let captureHeaderFooter: "oddHeader" | "oddFooter" | null = null;
  let headerFooterSeen = false;
  let rowBreakCount: number | undefined;
  let rowManualBreakCount: number | undefined;
  let columnBreakCount: number | undefined;
  let columnManualBreakCount: number | undefined;

  const markSeen = (name: string): void => {
    if (seen.has(name)) invalidFile(`Worksheet ${JSON.stringify(sheetName)} contains duplicate ${name} elements.`);
    seen.add(name);
    printFeatureSeen = true;
  };

  for (const token of tokenizeXml(bytes)) {
    if (token.type === "text" || token.type === "cdata") {
      if (captureHeaderFooter === "oddHeader") oddHeader += token.value;
      if (captureHeaderFooter === "oddFooter") oddFooter += token.value;
      continue;
    }
    if (token.type === "end-element") {
      const ended = stack.pop();
      if (isParent(ended, "oddHeader") || isParent(ended, "oddFooter")) {
        if (captureHeaderFooter === "oddHeader") oddHeader = readXstringText(ended, oddHeader);
        if (captureHeaderFooter === "oddFooter") oddFooter = readXstringText(ended, oddFooter);
        captureHeaderFooter = null;
      }
      continue;
    }
    if (token.type !== "start-element") continue;
    const parent = stack[stack.length - 1];
    if (isSpreadsheetMlNamespace(token.name.namespaceUri)) {
      if (token.name.localName === "pageSetUpPr" && isParent(parent, "sheetPr")) {
        fitToPage = parseBoolean(attribute(token, "fitToPage"), false);
        if (fitToPage || attribute(token, "autoPageBreaks") !== undefined) printFeatureSeen = true;
      } else if (token.name.localName === "printOptions" && isParent(parent, "worksheet")) {
        markSeen("printOptions");
        const gridLines = parseBoolean(attribute(token, "gridLines"), false);
        const gridLinesSet = parseBoolean(attribute(token, "gridLinesSet"), false);
        printGridlines = gridLines && gridLinesSet;
        printHeadings = parseBoolean(attribute(token, "headings"), false);
        if (
          parseBoolean(attribute(token, "horizontalCentered"), false)
          || parseBoolean(attribute(token, "verticalCentered"), false)
        ) {
          warnings.add("print-settings", "Printed-page centering is not represented by the supported model.", sheetName);
        }
      } else if (token.name.localName === "pageMargins" && isParent(parent, "worksheet")) {
        markSeen("pageMargins");
        margins = parseMargins(token, warnings, sheetName);
      } else if (token.name.localName === "pageSetup" && isParent(parent, "worksheet")) {
        markSeen("pageSetup");
        const rawOrientation = attribute(token, "orientation");
        if (rawOrientation === undefined || rawOrientation === "portrait") orientation = "portrait";
        else if (rawOrientation === "landscape") orientation = "landscape";
        else {
          warnings.add("print-settings", "Unsupported page orientation is imported as portrait.", sheetName);
          orientation = "portrait";
        }
        paperSize = parsePaperSize(token, warnings, sheetName);
        const rawScale = attribute(token, "scale");
        if (rawScale === "0") {
          warnings.add(
            "print-settings",
            "A producer-specific zero print scale is imported as actual size.",
            sheetName,
          );
          pageScale = undefined;
        } else {
          pageScale = parseNumber(rawScale, "The print scale", {
            minimum: 10,
            maximum: 400,
            integer: true,
          });
        }
        fitToWidth = parseNumber(attribute(token, "fitToWidth"), "The fit-to-width page count", {
          minimum: 0,
          integer: true,
        });
        fitToHeight = parseNumber(attribute(token, "fitToHeight"), "The fit-to-height page count", {
          minimum: 0,
          integer: true,
        });
        const unsupportedTrue = ["blackAndWhite", "draft", "useFirstPageNumber"]
          .some((name) => parseBoolean(attribute(token, name), false));
        const pageOrder = attribute(token, "pageOrder");
        const comments = attribute(token, "cellComments");
        const errors = attribute(token, "errors");
        if (
          unsupportedTrue
          || (pageOrder !== undefined && pageOrder !== "downThenOver")
          || (comments !== undefined && comments !== "none")
          || (errors !== undefined && errors !== "displayed")
          || ["firstPageNumber", "horizontalDpi", "verticalDpi", "copies"]
            .some((name) => attribute(token, name) !== undefined)
        ) {
          warnings.add(
            "print-settings",
            "Advanced page order, rendering, first-page, DPI, and copy settings are not represented by the supported model.",
            sheetName,
          );
        }
      } else if (token.name.localName === "headerFooter" && isParent(parent, "worksheet")) {
        markSeen("headerFooter");
        headerFooterSeen = true;
        if (
          parseBoolean(attribute(token, "differentFirst"), false)
          || parseBoolean(attribute(token, "differentOddEven"), false)
          || !parseBoolean(attribute(token, "scaleWithDoc"), true)
          || !parseBoolean(attribute(token, "alignWithMargins"), true)
        ) {
          warnings.add(
            "print-settings",
            "First/even-page and advanced header/footer presentation settings are not preserved.",
            sheetName,
          );
        }
      } else if (
        (token.name.localName === "oddHeader" || token.name.localName === "oddFooter")
        && isParent(parent, "headerFooter")
      ) {
        captureHeaderFooter = token.name.localName;
      } else if (
        ["evenHeader", "evenFooter", "firstHeader", "firstFooter"].includes(token.name.localName)
        && isParent(parent, "headerFooter")
      ) {
        warnings.add(
          "print-settings",
          "First-page and even-page header/footer variants are not imported.",
          sheetName,
        );
      } else if (token.name.localName === "rowBreaks" && isParent(parent, "worksheet")) {
        markSeen("rowBreaks");
        rowBreakCount = parseNumber(attribute(token, "count"), "The row-break count", {
          minimum: 0,
          integer: true,
        });
        rowManualBreakCount = parseNumber(attribute(token, "manualBreakCount"), "The manual row-break count", {
          minimum: 0,
          integer: true,
        });
      } else if (token.name.localName === "colBreaks" && isParent(parent, "worksheet")) {
        markSeen("colBreaks");
        columnBreakCount = parseNumber(attribute(token, "count"), "The column-break count", {
          minimum: 0,
          integer: true,
        });
        columnManualBreakCount = parseNumber(attribute(token, "manualBreakCount"), "The manual column-break count", {
          minimum: 0,
          integer: true,
        });
      } else if (token.name.localName === "brk" && (isParent(parent, "rowBreaks") || isParent(parent, "colBreaks"))) {
        const isRow = isParent(parent, "rowBreaks");
        const id = parseNumber(attribute(token, "id"), "A page-break id", {
          minimum: 0,
          maximum: isRow ? MAX_XLSX_ROWS - 1 : MAX_XLSX_COLUMNS - 1,
          integer: true,
        });
        if (id === undefined) invalidFile("A page break is missing its id.");
        const manual = parseBoolean(attribute(token, "man"), false);
        if (!manual || id === 0) {
          warnings.add(
            "print-settings",
            "Automatic or leading-edge page breaks are not represented by the supported model.",
            sheetName,
          );
        } else {
          const target = isRow ? manualRowBreaks : manualColumnBreaks;
          if (target.includes(id)) invalidFile("A worksheet contains a duplicate manual page break.");
          target.push(id);
          if (target.length > MAX_MANUAL_BREAKS_PER_AXIS) {
            throw new XlsxWorkbookFormatError(
              "file-too-large",
              "A worksheet contains too many manual page breaks.",
            );
          }
        }
        const min = parseNumber(attribute(token, "min"), "A page-break minimum", {
          minimum: 0,
          integer: true,
        });
        const max = parseNumber(attribute(token, "max"), "A page-break maximum", {
          minimum: 0,
          integer: true,
        });
        const expectedMax = isRow ? MAX_XLSX_COLUMNS - 1 : MAX_XLSX_ROWS - 1;
        if ((min !== undefined && min !== 0) || (max !== undefined && max !== expectedMax)) {
          warnings.add("print-settings", "Partial-axis page breaks are normalized to full-axis breaks.", sheetName);
        }
      }
    }
    stack.push({ localName: token.name.localName, namespaceUri: token.name.namespaceUri });
  }

  if (!printFeatureSeen) return undefined;
  if (rowBreakCount !== undefined && rowBreakCount < manualRowBreaks.length) {
    invalidFile("The row-break count is smaller than its manual break children.");
  }
  if (rowManualBreakCount !== undefined && rowManualBreakCount !== manualRowBreaks.length) {
    invalidFile("The manual row-break count does not match its children.");
  }
  if (columnBreakCount !== undefined && columnBreakCount < manualColumnBreaks.length) {
    invalidFile("The column-break count is smaller than its manual break children.");
  }
  if (columnManualBreakCount !== undefined && columnManualBreakCount !== manualColumnBreaks.length) {
    invalidFile("The manual column-break count does not match its children.");
  }
  if (fitToPage) {
    const width = fitToWidth ?? 1;
    const height = fitToHeight ?? 1;
    if (width === 1 && height === 0) scaling = { kind: "fit-width" };
    else if (width === 0 && height === 1) scaling = { kind: "fit-height" };
    else {
      scaling = { kind: "fit-page" };
      if (width !== 1 || height !== 1) {
        warnings.add(
          "print-settings",
          "Multi-page fit dimensions are normalized to fit on one page.",
          sheetName,
        );
      }
    }
  } else if (pageScale !== undefined && pageScale !== 100) {
    scaling = { kind: "percentage", percentage: pageScale };
  }
  const header = parseHeaderFooterSections(oddHeader, warnings, sheetName);
  const footer = parseHeaderFooterSections(oddFooter, warnings, sheetName);
  return normalizeWorksheetPrintSettings({
    orientation,
    paperSize,
    margins,
    scaling,
    printGridlines,
    printHeadings,
    ...(manualRowBreaks.length > 0 ? { manualRowBreaks } : {}),
    ...(manualColumnBreaks.length > 0 ? { manualColumnBreaks } : {}),
    ...(headerFooterSeen && (header || footer)
      ? { headerFooter: { ...(header ? { header } : {}), ...(footer ? { footer } : {}) } }
      : {}),
  });
}

function splitUnion(expression: string): string[] {
  const parts: string[] = [];
  let current = "";
  let quoted = false;
  let bracketDepth = 0;
  for (let index = 0; index < expression.length; index += 1) {
    const char = expression[index]!;
    if (char === "'") {
      current += char;
      if (quoted && expression[index + 1] === "'") {
        current += expression[++index]!;
      } else {
        quoted = !quoted;
      }
      continue;
    }
    if (!quoted && char === "[") bracketDepth += 1;
    if (!quoted && char === "]") bracketDepth = Math.max(0, bracketDepth - 1);
    if (!quoted && bracketDepth === 0 && char === ",") {
      parts.push(current.trim());
      current = "";
    } else {
      current += char;
    }
  }
  if (current.trim() || parts.length > 0) parts.push(current.trim());
  return parts;
}

function unquoteSheetName(value: string): string | null {
  const trimmed = value.trim();
  if (/\[[^\]]+\]/.test(trimmed)) return null;
  if (trimmed.startsWith("'") && trimmed.endsWith("'")) {
    return trimmed.slice(1, -1).replace(/''/g, "'");
  }
  return trimmed;
}

function qualifiedReference(
  value: string,
  expectedSheetName: string,
): string | null {
  const separator = value.lastIndexOf("!");
  if (separator < 1) return null;
  const sheetName = unquoteSheetName(value.slice(0, separator));
  if (
    sheetName === null
    || sheetName.normalize("NFC").toLowerCase()
      !== expectedSheetName.normalize("NFC").toLowerCase()
  ) return null;
  return value.slice(separator + 1).trim();
}

const PRINT_ROW_REFERENCE = /^\$?([1-9]\d*):\$?([1-9]\d*)$/;
const PRINT_COLUMN_REFERENCE = /^\$?([A-Z]{1,3}):\$?([A-Z]{1,3})$/i;

function parsePrintAreaReference(value: string, sheetName: string): SelectionRange | null {
  const rangeText = qualifiedReference(value, sheetName);
  if (!rangeText) return null;
  const rowMatch = rangeText.match(PRINT_ROW_REFERENCE);
  if (rowMatch) {
    const start = Math.min(Number(rowMatch[1]), Number(rowMatch[2])) - 1;
    const end = Math.max(Number(rowMatch[1]), Number(rowMatch[2])) - 1;
    return end < MAX_XLSX_ROWS ? {start: {row: start, col: 0}, end: {row: end, col: MAX_XLSX_COLUMNS - 1}} : null;
  }
  const columnMatch = rangeText.match(PRINT_COLUMN_REFERENCE);
  if (columnMatch) {
    const first = labelToCoord(`${columnMatch[1]}1`)?.col, last = labelToCoord(`${columnMatch[2]}1`)?.col;
    if (first === undefined || last === undefined || Math.max(first, last) >= MAX_XLSX_COLUMNS) return null;
    return {start: {row: 0, col: Math.min(first, last)}, end: {row: MAX_XLSX_ROWS - 1, col: Math.max(first, last)}};
  }
  const [startText, endText = startText, extra] = rangeText.split(":");
  if (extra !== undefined || !startText || !endText) return null;
  if (!/^\$?[A-Z]{1,3}\$?[1-9]\d*$/i.test(startText) || !/^\$?[A-Z]{1,3}\$?[1-9]\d*$/i.test(endText)) {
    return null;
  }
  const start = labelToCoord(startText.replace(/\$/g, ""));
  const end = labelToCoord(endText.replace(/\$/g, ""));
  if (
    !start || !end
    || start.row < 0 || start.col < 0
    || end.row < start.row || end.col < start.col
    || end.row >= MAX_XLSX_ROWS || end.col >= MAX_XLSX_COLUMNS
  ) return null;
  return { start, end };
}

function parsePrintTitleReference(
  value: string,
  sheetName: string,
): { axis: "row" | "column"; range: WorksheetPrintTitleRange } | null {
  const rangeText = qualifiedReference(value, sheetName);
  if (!rangeText) return null;
  const rowMatch = rangeText.match(PRINT_ROW_REFERENCE);
  if (rowMatch) {
    const start = Number(rowMatch[1]) - 1;
    const end = Number(rowMatch[2]) - 1;
    return start <= end && end < MAX_XLSX_ROWS
      ? { axis: "row", range: { start, end } }
      : null;
  }
  const columnMatch = rangeText.match(PRINT_COLUMN_REFERENCE);
  if (!columnMatch) return null;
  const start = labelToCoord(`${columnMatch[1]}1`)?.col;
  const end = labelToCoord(`${columnMatch[2]}1`)?.col;
  return start !== undefined && end !== undefined && start <= end && end < MAX_XLSX_COLUMNS
    ? { axis: "column", range: { start, end } }
    : null;
}

export function applySpreadsheetMlPrintDefinedNames(
  definedNames: readonly XlsxCoreDefinedNameRecord[],
  sheets: readonly XlsxCoreWorksheetRecord[],
  warnings: SpreadsheetMlPrintWarningSink,
): { definedNames: XlsxCoreDefinedNameRecord[]; sheets: XlsxCoreWorksheetRecord[] } {
  const remaining: XlsxCoreDefinedNameRecord[] = [];
  const nextSheets = [...sheets];
  const seenBuiltInSemantics = new Map<string, string>();
  for (const definedName of definedNames) {
    const normalizedName = definedName.name.normalize("NFC").toLowerCase();
    const isArea = normalizedName === "_xlnm.print_area";
    const isTitles = normalizedName === "_xlnm.print_titles";
    if (!isArea && !isTitles) {
      remaining.push(definedName);
      continue;
    }
    const sheetIndex = definedName.localSheetIndex;
    const sheet = sheetIndex === undefined ? undefined : nextSheets[sheetIndex];
    if (!sheet) {
      warnings.add(
        "print-settings",
        `The ${isArea ? "print area" : "print titles"} defined name has no valid local worksheet and was ignored.`,
      );
      continue;
    }
    const parts = splitUnion(definedName.expression);
    if (isArea) {
      if (parts.length > MAX_PRINT_AREAS_PER_SHEET) {
        throw new XlsxWorkbookFormatError("file-too-large", "A worksheet contains too many print areas.");
      }
      const printArea = parts
        .map((part) => parsePrintAreaReference(part, sheet.name))
        .filter((range): range is SelectionRange => range !== null);
      if (printArea.length !== parts.length || printArea.length === 0) {
        warnings.add(
          "print-settings",
          "Unsupported or cross-sheet print-area expressions were not imported.",
          sheet.name,
        );
      }
      if (printArea.length > 0) {
        const key = `${sheetIndex}:area`;
        const semantics = JSON.stringify(printArea);
        const prior = seenBuiltInSemantics.get(key);
        if (prior !== undefined) {
          if (prior !== semantics) {
            invalidFile("A worksheet contains conflicting duplicate print-area defined names.");
          }
          continue;
        }
        seenBuiltInSemantics.set(key, semantics);
        nextSheets[sheetIndex!] = {
          ...sheet,
          printSettings: normalizeWorksheetPrintSettings({
            ...sheet.printSettings,
            printArea,
          }),
        };
      }
      continue;
    }
    let repeatRows: WorksheetPrintTitleRange | undefined;
    let repeatColumns: WorksheetPrintTitleRange | undefined;
    let invalid = parts.length === 0;
    for (const part of parts) {
      const parsed = parsePrintTitleReference(part, sheet.name);
      if (!parsed || (parsed.axis === "row" ? repeatRows : repeatColumns)) {
        invalid = true;
        continue;
      }
      if (parsed.axis === "row") repeatRows = parsed.range;
      else repeatColumns = parsed.range;
    }
    if (invalid) {
      warnings.add(
        "print-settings",
        "Unsupported or cross-sheet repeating-title expressions were not imported.",
        sheet.name,
      );
    }
    if (repeatRows || repeatColumns) {
      const key = `${sheetIndex}:titles`;
      const semantics = JSON.stringify({ repeatRows, repeatColumns });
      const prior = seenBuiltInSemantics.get(key);
      if (prior !== undefined) {
        if (prior !== semantics) {
          invalidFile("A worksheet contains conflicting duplicate print-title defined names.");
        }
        continue;
      }
      seenBuiltInSemantics.set(key, semantics);
      nextSheets[sheetIndex!] = {
        ...sheet,
        printSettings: normalizeWorksheetPrintSettings({
          ...sheet.printSettings,
          ...(repeatRows ? { repeatRows } : {}),
          ...(repeatColumns ? { repeatColumns } : {}),
        }),
      };
    }
  }
  return { definedNames: remaining, sheets: nextSheets };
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

function formatNumber(value: number): string {
  return Number(value.toFixed(6)).toString();
}

function writeHeaderFooterField(field: WorksheetHeaderFooterField): string {
  switch (field.kind) {
    case "text": return field.text.replace(/&/g, "&&");
    case "page-number": return "&P";
    case "page-count": return "&N";
    case "workbook-name": return "&F";
    case "sheet-name": return "&A";
    case "date": return "&D";
    case "time": return "&T";
  }
}

function writeHeaderFooterSections(sections: WorksheetHeaderFooterSections | undefined): string {
  if (!sections) return "";
  return [
    sections.left ? `&L${writeHeaderFooterField(sections.left)}` : "",
    sections.center ? `&C${writeHeaderFooterField(sections.center)}` : "",
    sections.right ? `&R${writeHeaderFooterField(sections.right)}` : "",
  ].join("");
}

export interface SpreadsheetMlPrintElements {
  sheetProperties?: XmlElementNode;
  printOptions: XmlElementNode;
  pageMargins: XmlElementNode;
  pageSetup: XmlElementNode;
  headerFooter?: XmlElementNode;
  rowBreaks?: XmlElementNode;
  columnBreaks?: XmlElementNode;
}

function assertPrintSettings(source: WorksheetPrintSettings): void {
  if (source.orientation !== "portrait" && source.orientation !== "landscape") {
    invalidFile("A worksheet print orientation is invalid.");
  }
  if (source.paperSize.kind === "preset") {
    if (!(source.paperSize.id in PAPER_SIZE_IDS)) invalidFile("A worksheet paper-size preset is invalid.");
  } else if (
    !Number.isFinite(source.paperSize.widthMm)
    || !Number.isFinite(source.paperSize.heightMm)
    || source.paperSize.widthMm < 25
    || source.paperSize.widthMm > 2_000
    || source.paperSize.heightMm < 25
    || source.paperSize.heightMm > 2_000
  ) {
    invalidFile("Custom worksheet paper dimensions are invalid.");
  }
  if (source.margins.kind === "preset") {
    if (!(source.margins.id in MARGIN_PRESETS)) invalidFile("A worksheet margin preset is invalid.");
  } else if ([
    source.margins.topMm,
    source.margins.rightMm,
    source.margins.bottomMm,
    source.margins.leftMm,
  ].some((value) => !Number.isFinite(value) || value < 0 || value > 250)) {
    invalidFile("Custom worksheet margins are invalid.");
  }
  if (
    source.scaling.kind === "percentage"
    && (
      !Number.isInteger(source.scaling.percentage)
      || source.scaling.percentage < 10
      || source.scaling.percentage > 400
    )
  ) invalidFile("A worksheet print percentage is invalid.");
  const areas = source.printArea ?? [];
  if (areas.length > MAX_PRINT_AREAS_PER_SHEET) {
    throw new XlsxWorkbookFormatError("file-too-large", "A worksheet contains too many print areas.");
  }
  for (const range of areas) {
    if (
      !Number.isInteger(range.start.row)
      || !Number.isInteger(range.start.col)
      || !Number.isInteger(range.end.row)
      || !Number.isInteger(range.end.col)
      || range.start.row < 0
      || range.start.col < 0
      || range.end.row < range.start.row
      || range.end.col < range.start.col
      || range.end.row >= MAX_XLSX_ROWS
      || range.end.col >= MAX_XLSX_COLUMNS
    ) invalidFile("A worksheet print area is outside the XLSX grid.");
  }
  const assertBreaks = (values: readonly number[], maximum: number, label: string): void => {
    if (values.length > MAX_MANUAL_BREAKS_PER_AXIS) {
      throw new XlsxWorkbookFormatError("file-too-large", `A worksheet contains too many manual ${label} breaks.`);
    }
    const seen = new Set<number>();
    for (const value of values) {
      if (!Number.isInteger(value) || value <= 0 || value >= maximum || seen.has(value)) {
        invalidFile(`A worksheet contains an invalid or duplicate manual ${label} break.`);
      }
      seen.add(value);
    }
  };
  assertBreaks(source.manualRowBreaks ?? [], MAX_XLSX_ROWS, "row");
  assertBreaks(source.manualColumnBreaks ?? [], MAX_XLSX_COLUMNS, "column");
  const assertTitle = (
    value: WorksheetPrintTitleRange | undefined,
    maximum: number,
    label: string,
  ): void => {
    if (!value) return;
    if (
      !Number.isInteger(value.start)
      || !Number.isInteger(value.end)
      || value.start < 0
      || value.end < value.start
      || value.end >= maximum
    ) invalidFile(`A worksheet repeating-${label} range is invalid.`);
  };
  assertTitle(source.repeatRows, MAX_XLSX_ROWS, "row");
  assertTitle(source.repeatColumns, MAX_XLSX_COLUMNS, "column");
  for (const sections of [source.headerFooter?.header, source.headerFooter?.footer]) {
    if (!sections) continue;
    for (const field of [sections.left, sections.center, sections.right]) {
      if (!field) continue;
      if (field.kind === "text") {
        if (typeof field.text !== "string" || field.text.length > MAX_HEADER_FOOTER_TEXT_LENGTH) {
          invalidFile("Worksheet header/footer text is invalid or overlong.");
        }
      } else if (![
        "page-number",
        "page-count",
        "workbook-name",
        "sheet-name",
        "date",
        "time",
      ].includes(field.kind)) {
        invalidFile("A worksheet header/footer field is invalid.");
      }
    }
  }
}

export function writeSpreadsheetMlPrintElements(
  source: WorksheetPrintSettings,
): SpreadsheetMlPrintElements {
  assertPrintSettings(source);
  const settings = normalizeWorksheetPrintSettings(source);
  const fitToPage = settings.scaling.kind === "fit-width"
    || settings.scaling.kind === "fit-height"
    || settings.scaling.kind === "fit-page";
  const marginValues = settings.margins.kind === "preset"
    ? MARGIN_PRESETS[settings.margins.id]
    : {
        top: settings.margins.topMm / MM_PER_INCH,
        right: settings.margins.rightMm / MM_PER_INCH,
        bottom: settings.margins.bottomMm / MM_PER_INCH,
        left: settings.margins.leftMm / MM_PER_INCH,
      };
  const pageSetupAttributes: XmlWriteAttribute[] = [
    plainAttribute("orientation", settings.orientation),
    ...(settings.paperSize.kind === "preset"
      ? [plainAttribute("paperSize", String(PAPER_SIZE_IDS[settings.paperSize.id]))]
      : [
          plainAttribute("paperWidth", `${formatNumber(settings.paperSize.widthMm)}mm`),
          plainAttribute("paperHeight", `${formatNumber(settings.paperSize.heightMm)}mm`),
        ]),
    ...(settings.scaling.kind === "percentage"
      ? [plainAttribute("scale", String(settings.scaling.percentage))]
      : settings.scaling.kind === "actual"
        ? [plainAttribute("scale", "100")]
        : settings.scaling.kind === "fit-width"
          ? [plainAttribute("fitToWidth", "1"), plainAttribute("fitToHeight", "0")]
          : settings.scaling.kind === "fit-height"
            ? [plainAttribute("fitToWidth", "0"), plainAttribute("fitToHeight", "1")]
            : [plainAttribute("fitToWidth", "1"), plainAttribute("fitToHeight", "1")]),
  ];
  const header = writeHeaderFooterSections(settings.headerFooter?.header);
  const footer = writeHeaderFooterSections(settings.headerFooter?.footer);
  const writeBreaks = (axis: "row" | "column", values: readonly number[]): XmlElementNode | undefined => {
    if (values.length === 0) return undefined;
    const max = axis === "row" ? MAX_XLSX_COLUMNS - 1 : MAX_XLSX_ROWS - 1;
    return element(axis === "row" ? "rowBreaks" : "colBreaks", [
      plainAttribute("count", String(values.length)),
      plainAttribute("manualBreakCount", String(values.length)),
    ], values.map((value) => element("brk", [
      plainAttribute("id", String(value)),
      plainAttribute("min", "0"),
      plainAttribute("max", String(max)),
      plainAttribute("man", "1"),
    ])));
  };
  const rowBreaks = writeBreaks("row", settings.manualRowBreaks ?? []);
  const columnBreaks = writeBreaks("column", settings.manualColumnBreaks ?? []);
  return {
    ...(fitToPage
      ? {
          sheetProperties: element("sheetPr", [], [
            element("pageSetUpPr", [plainAttribute("fitToPage", "1")]),
          ]),
        }
      : {}),
    printOptions: element("printOptions", [
      plainAttribute("headings", settings.printHeadings ? "1" : "0"),
      plainAttribute("gridLines", settings.printGridlines ? "1" : "0"),
      plainAttribute("gridLinesSet", "1"),
    ]),
    pageMargins: element("pageMargins", [
      plainAttribute("left", formatNumber(marginValues.left)),
      plainAttribute("right", formatNumber(marginValues.right)),
      plainAttribute("top", formatNumber(marginValues.top)),
      plainAttribute("bottom", formatNumber(marginValues.bottom)),
      plainAttribute("header", "0.3"),
      plainAttribute("footer", "0.3"),
    ]),
    pageSetup: element("pageSetup", pageSetupAttributes),
    ...(header || footer
      ? {
          headerFooter: element("headerFooter", [], [
            ...(header ? [element("oddHeader", [], [{ type: "text", value: header }])] : []),
            ...(footer ? [element("oddFooter", [], [{ type: "text", value: footer }])] : []),
          ]),
        }
      : {}),
    ...(rowBreaks ? { rowBreaks } : {}),
    ...(columnBreaks ? { columnBreaks } : {}),
  };
}

function quoteSheetName(name: string): string {
  return `'${name.replace(/'/g, "''")}'`;
}

function absoluteArea(range: SelectionRange): string {
  if (range.start.col === 0 && range.end.col === MAX_XLSX_COLUMNS - 1)
    return `$${range.start.row + 1}:$${range.end.row + 1}`;
  if (range.start.row === 0 && range.end.row === MAX_XLSX_ROWS - 1)
    return `$${colToLetter(range.start.col)}:$${colToLetter(range.end.col)}`;
  const start = `$${colToLetter(range.start.col)}$${range.start.row + 1}`;
  const end = `$${colToLetter(range.end.col)}$${range.end.row + 1}`;
  return start === end ? start : `${start}:${end}`;
}

export function createSpreadsheetMlPrintDefinedNames(
  sheets: readonly XlsxCoreWorksheetRecord[],
): XlsxCoreDefinedNameRecord[] {
  const records: XlsxCoreDefinedNameRecord[] = [];
  sheets.forEach((sheet, localSheetIndex) => {
    if (sheet.printSettings) assertPrintSettings(sheet.printSettings);
    const settings = sheet.printSettings
      ? normalizeWorksheetPrintSettings(sheet.printSettings)
      : undefined;
    if (!settings) return;
    const qualifier = `${quoteSheetName(sheet.name)}!`;
    if (settings.printArea?.length) {
      if (settings.printArea.length > MAX_PRINT_AREAS_PER_SHEET) {
        throw new XlsxWorkbookFormatError("file-too-large", "A worksheet contains too many print areas.");
      }
      records.push({
        name: "_xlnm.Print_Area",
        expression: settings.printArea.map((range) => `${qualifier}${absoluteArea(range)}`).join(","),
        localSheetIndex,
      });
    }
    const titles = [
      ...(settings.repeatRows
        ? [`${qualifier}$${settings.repeatRows.start + 1}:$${settings.repeatRows.end + 1}`]
        : []),
      ...(settings.repeatColumns
        ? [`${qualifier}$${colToLetter(settings.repeatColumns.start)}:$${colToLetter(settings.repeatColumns.end)}`]
        : []),
    ];
    if (titles.length > 0) {
      records.push({
        name: "_xlnm.Print_Titles",
        expression: titles.join(","),
        localSheetIndex,
      });
    }
  });
  return records;
}
