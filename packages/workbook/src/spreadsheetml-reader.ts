import { labelToCoord } from "@msheet/core/cell-address";
import { translateFormulaReferences } from "@msheet/formula-language";
import {
  readOoxmlPackageGraph,
  tokenizeXml,
  type OoxmlPackage,
  type XmlStartElementToken,
} from "@msheet/ooxml";
import type {
  DecodedXlsxCoreWorkbook,
  XlsxCoreCalculationMode,
  XlsxCoreCellRecord,
  XlsxCoreCellValue,
  XlsxCoreColumnDimensionRecord,
  XlsxCoreDefinedNameRecord,
  XlsxCoreFormulaKind,
  XlsxCoreMergeRecord,
  XlsxCoreRowDimensionRecord,
  XlsxCoreSheetVisibility,
  XlsxCoreStyleRecord,
  XlsxCoreWorksheetRecord,
} from "./xlsx-core-records";
import { normalizeSpreadsheetFormula } from "./spreadsheetml-formulas";
import { parseSpreadsheetMlStyles } from "./spreadsheetml-styles";
import { parseDynamicArrayMetadata } from "./spreadsheetml-metadata";
import { parseSpreadsheetMlTheme } from "./spreadsheetml-theme";
import {
  XlsxWorkbookFormatError,
  type XlsxCompatibilityWarning,
  type XlsxCompatibilityWarningCode,
} from "./xlsx-workbook";

const TRANSITIONAL_SPREADSHEETML_NAMESPACE =
  "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const STRICT_SPREADSHEETML_NAMESPACE =
  "http://purl.oclc.org/ooxml/spreadsheetml/main";
const TRANSITIONAL_DOCUMENT_RELATIONSHIPS_NAMESPACE =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const STRICT_DOCUMENT_RELATIONSHIPS_NAMESPACE =
  "http://purl.oclc.org/ooxml/officeDocument/relationships";
const MAX_XLSX_ROWS = 1_048_576;
const MAX_XLSX_COLUMNS = 16_384;
const MAX_PROJECTED_FORMULA_CELLS = 100_000;
const MAX_XLSX_DEFINED_NAME_LENGTH = 255;
const MAX_XLSX_DEFINED_NAME_EXPRESSION_LENGTH = 8_192;

interface WorkbookSheetDescriptor {
  name: string;
  relationshipId: string;
  visibility: XlsxCoreSheetVisibility;
}

interface ParsedWorkbookPart {
  calculationMode: XlsxCoreCalculationMode;
  dateSystem: "1900" | "1904";
  definedNames: XlsxCoreDefinedNameRecord[];
  fullCalculationOnLoad: boolean;
  sheets: WorkbookSheetDescriptor[];
}

interface MutableDefinedName {
  name: string;
  expression: string;
  localSheetIndex?: number;
  hidden?: boolean;
  comment?: string;
}

interface SharedStringEntry {
  text: string;
  richText: boolean;
}

interface ElementFrame {
  localName: string;
  namespaceUri: string | null;
}

interface MutableCell {
  row: number;
  col: number;
  type: string;
  styleIndex?: number;
  formulaKind: XlsxCoreFormulaKind;
  formulaReference?: string;
  formulaSharedIndex?: number;
  formulaSeen: boolean;
  formulaText: string;
  valueSeen: boolean;
  valueText: string;
  inlineText: string;
  richInlineText: boolean;
  metadataIndex?: number;
}

class WarningBag {
  private readonly warnings = new Map<string, XlsxCompatibilityWarning>();

  add(code: XlsxCompatibilityWarningCode, message: string, sheetName?: string): void {
    const key = `${code}:${sheetName ?? "workbook"}`;
    if (!this.warnings.has(key)) {
      this.warnings.set(key, {
        code,
        message,
        ...(sheetName ? { sheetName } : {}),
      });
    }
  }

  values(): XlsxCompatibilityWarning[] {
    return [...this.warnings.values()];
  }
}

function invalidFile(message: string): never {
  throw new XlsxWorkbookFormatError("invalid-file", message);
}

function isSpreadsheetMlNamespace(namespaceUri: string | null): boolean {
  return namespaceUri === TRANSITIONAL_SPREADSHEETML_NAMESPACE
    || namespaceUri === STRICT_SPREADSHEETML_NAMESPACE;
}

function isDocumentRelationshipsNamespace(namespaceUri: string | null): boolean {
  return namespaceUri === TRANSITIONAL_DOCUMENT_RELATIONSHIPS_NAMESPACE
    || namespaceUri === STRICT_DOCUMENT_RELATIONSHIPS_NAMESPACE;
}

function isSpreadsheetParent(
  frame: ElementFrame | undefined,
  localName: string,
): boolean {
  return frame?.localName === localName
    && isSpreadsheetMlNamespace(frame.namespaceUri);
}

function hasSpreadsheetAncestor(stack: readonly ElementFrame[], localName: string): boolean {
  return stack.some((frame) => isSpreadsheetParent(frame, localName));
}

function attribute(
  token: XmlStartElementToken,
  localName: string,
  namespaceUri: string | null = null,
): string | undefined {
  return token.attributes.find((candidate) => (
    candidate.name.localName === localName
    && candidate.name.namespaceUri === namespaceUri
  ))?.value;
}

function parseBoolean(value: string | undefined, fallback: boolean): boolean {
  if (value === undefined) return fallback;
  if (value === "1" || value === "true") return true;
  if (value === "0" || value === "false") return false;
  return invalidFile(`SpreadsheetML contains an invalid boolean: ${JSON.stringify(value)}.`);
}

function parseUnsignedInteger(
  value: string | undefined,
  label: string,
  options: { minimum?: number; maximum?: number } = {},
): number | undefined {
  if (value === undefined) return undefined;
  if (!/^[0-9]+$/.test(value)) {
    return invalidFile(`${label} must be an unsigned integer.`);
  }
  const parsed = Number(value);
  if (
    !Number.isSafeInteger(parsed)
    || parsed < (options.minimum ?? 0)
    || parsed > (options.maximum ?? Number.MAX_SAFE_INTEGER)
  ) {
    return invalidFile(`${label} is outside the supported range.`);
  }
  return parsed;
}

function parsePaneSplit(
  value: string | undefined,
  label: string,
  maximum: number,
): number {
  if (value === undefined) return 0;
  const parsed = Number(value);
  if (!Number.isInteger(parsed) || parsed < 0 || parsed > maximum) {
    return invalidFile(`${label} must be a non-negative integral split.`);
  }
  return parsed;
}

function parseNonNegativeNumber(
  value: string | undefined,
  label: string,
): number | undefined {
  if (value === undefined) return undefined;
  const parsed = Number(value);
  if (!Number.isFinite(parsed) || parsed < 0) {
    return invalidFile(`${label} must be a non-negative number.`);
  }
  return parsed;
}

function parseSheetVisibility(value: string | undefined): XlsxCoreSheetVisibility {
  if (value === undefined || value === "visible") return "visible";
  if (value === "hidden") return "hidden";
  if (value === "veryHidden") return "very-hidden";
  return invalidFile(`The worksheet visibility is invalid: ${JSON.stringify(value)}.`);
}

function parseCalculationMode(value: string | undefined): XlsxCoreCalculationMode {
  if (value === undefined || value === "auto") return "automatic";
  if (value === "autoNoTable") return "automatic-except-tables";
  if (value === "manual") return "manual";
  return invalidFile(`The workbook calculation mode is invalid: ${JSON.stringify(value)}.`);
}

function parseWorkbookPart(bytes: Uint8Array, warnings: WarningBag): ParsedWorkbookPart {
  const sheets: WorkbookSheetDescriptor[] = [];
  const definedNames: XlsxCoreDefinedNameRecord[] = [];
  const sheetIds = new Set<number>();
  const elementStack: ElementFrame[] = [];
  let rootSeen = false;
  let definedNamesSeen = false;
  let currentDefinedName: MutableDefinedName | null = null;
  let dateSystem: "1900" | "1904" = "1900";
  let calculationMode: XlsxCoreCalculationMode = "automatic";
  let fullCalculationOnLoad = false;

  for (const token of tokenizeXml(bytes)) {
    if (token.type === "text" || token.type === "cdata") {
      if (currentDefinedName) currentDefinedName.expression += token.value;
      continue;
    }
    if (token.type === "end-element") {
      const ended = elementStack.pop();
      if (isSpreadsheetParent(ended, "definedName")) {
        if (!currentDefinedName) invalidFile("A workbook defined name is malformed.");
        const expression = currentDefinedName.expression.trim();
        if (!expression) invalidFile("A workbook defined name has no expression.");
        if (expression.length > MAX_XLSX_DEFINED_NAME_EXPRESSION_LENGTH) {
          invalidFile("A workbook defined-name expression exceeds Excel's supported length.");
        }
        const normalizedExpression = expression.startsWith("=") ? expression.slice(1) : expression;
        if (!normalizedExpression) invalidFile("A workbook defined name has no expression.");
        definedNames.push({
          name: currentDefinedName.name,
          expression: normalizedExpression,
          ...(currentDefinedName.localSheetIndex !== undefined
            ? { localSheetIndex: currentDefinedName.localSheetIndex }
            : {}),
          ...(currentDefinedName.hidden ? { hidden: true } : {}),
          ...(currentDefinedName.comment !== undefined
            ? { comment: currentDefinedName.comment }
            : {}),
        });
        currentDefinedName = null;
      }
      continue;
    }
    if (token.type !== "start-element") continue;

    const parent = elementStack[elementStack.length - 1];
    if (currentDefinedName) {
      invalidFile("A workbook defined name must contain text only.");
    }
    if (elementStack.length === 0) {
      if (
        rootSeen
        || token.name.localName !== "workbook"
        || !isSpreadsheetMlNamespace(token.name.namespaceUri)
      ) {
        invalidFile("The workbook part has an invalid root element.");
      }
      rootSeen = true;
    } else if (isSpreadsheetMlNamespace(token.name.namespaceUri)) {
      if (isSpreadsheetParent(parent, "workbook") && token.name.localName === "workbookPr") {
        dateSystem = parseBoolean(attribute(token, "date1904"), false) ? "1904" : "1900";
      } else if (isSpreadsheetParent(parent, "workbook") && token.name.localName === "calcPr") {
        calculationMode = parseCalculationMode(attribute(token, "calcMode"));
        fullCalculationOnLoad = parseBoolean(attribute(token, "fullCalcOnLoad"), false);
      } else if (isSpreadsheetParent(parent, "sheets") && token.name.localName === "sheet") {
        const name = attribute(token, "name");
        const sheetId = parseUnsignedInteger(attribute(token, "sheetId"), "The worksheet ID", {
          minimum: 1,
        });
        const relationshipId = token.attributes.find((candidate) => (
          candidate.name.localName === "id"
          && isDocumentRelationshipsNamespace(candidate.name.namespaceUri)
        ))?.value;
        if (!name || sheetId === undefined || !relationshipId) {
          invalidFile("A workbook sheet is missing its name, sheet ID, or relationship ID.");
        }
        if (sheetIds.has(sheetId)) invalidFile("The workbook contains a duplicate worksheet ID.");
        sheetIds.add(sheetId);
        sheets.push({
          name,
          relationshipId,
          visibility: parseSheetVisibility(attribute(token, "state")),
        });
      } else if (isSpreadsheetParent(parent, "workbook") && token.name.localName === "definedNames") {
        if (definedNamesSeen) invalidFile("The workbook contains duplicate defined-name collections.");
        definedNamesSeen = true;
      } else if (isSpreadsheetParent(parent, "definedNames") && token.name.localName === "definedName") {
        const name = attribute(token, "name")?.trim();
        if (!name || name.length > MAX_XLSX_DEFINED_NAME_LENGTH) {
          invalidFile("A workbook defined name has an invalid name length.");
        }
        const localSheetIndex = parseUnsignedInteger(
          attribute(token, "localSheetId"),
          "A workbook defined name's local sheet index",
        );
        const hidden = parseBoolean(attribute(token, "hidden"), false);
        const specialFlags = ["function", "vbProcedure", "workbookParameter", "publishToServer"]
          .some((name) => parseBoolean(attribute(token, name), false));
        const xlm = parseBoolean(attribute(token, "xlm"), false);
        if (specialFlags) {
          warnings.add(
            "named-ranges",
            "Defined-name function, procedure, parameter, and publishing metadata is not preserved.",
          );
        }
        if (xlm) warnings.add("macros", "XLM defined-name metadata is not preserved.");
        if (["customMenu", "description", "help", "statusBar", "shortcutKey", "functionGroupId"]
          .some((name) => attribute(token, name) !== undefined)) {
          warnings.add("named-ranges", "Defined-name presentation metadata is not preserved.");
        }
        currentDefinedName = {
          name,
          expression: "",
          ...(localSheetIndex !== undefined ? { localSheetIndex } : {}),
          ...(hidden ? { hidden: true } : {}),
          ...(attribute(token, "comment") !== undefined
            ? { comment: attribute(token, "comment") }
            : {}),
        };
      } else if (isSpreadsheetParent(parent, "workbook") && (
        token.name.localName === "externalReferences"
        || token.name.localName === "pivotCaches"
      )) {
        warnings.add(
          token.name.localName === "externalReferences" ? "external-links" : "pivot-tables",
          `${token.name.localName === "externalReferences" ? "External links" : "PivotTables"} are not imported by the first-party core codec yet.`,
        );
      }
    }
    elementStack.push({
      localName: token.name.localName,
      namespaceUri: token.name.namespaceUri,
    });
  }

  if (!rootSeen) invalidFile("The workbook part is empty.");
  if (sheets.length === 0) {
    throw new XlsxWorkbookFormatError(
      "empty-workbook",
      "The XLSX workbook does not contain any worksheets.",
    );
  }
  const foldedNames = new Set<string>();
  for (const sheet of sheets) {
    const folded = sheet.name.normalize("NFC").toLowerCase();
    if (foldedNames.has(folded)) invalidFile("The workbook contains duplicate worksheet names.");
    foldedNames.add(folded);
  }
  const definedNameKeys = new Set<string>();
  for (const definedName of definedNames) {
    if (
      definedName.localSheetIndex !== undefined
      && definedName.localSheetIndex >= sheets.length
    ) {
      invalidFile("A workbook defined name targets a missing local worksheet.");
    }
    const key = `${definedName.localSheetIndex ?? "workbook"}:${definedName.name.normalize("NFC").toLowerCase()}`;
    if (definedNameKeys.has(key)) {
      invalidFile("The workbook contains duplicate defined names in the same scope.");
    }
    definedNameKeys.add(key);
  }
  return { calculationMode, dateSystem, definedNames, fullCalculationOnLoad, sheets };
}

function parseSharedStrings(bytes: Uint8Array): SharedStringEntry[] {
  const strings: SharedStringEntry[] = [];
  const stack: ElementFrame[] = [];
  let rootSeen = false;
  let currentText: string | null = null;
  let currentRichText = false;
  let captureText = false;

  for (const token of tokenizeXml(bytes)) {
    if (token.type === "text" || token.type === "cdata") {
      if (captureText && currentText !== null) currentText += token.value;
      continue;
    }
    if (token.type === "end-element") {
      const ended = stack.pop();
      if (isSpreadsheetParent(ended, "t")) captureText = false;
      if (isSpreadsheetParent(ended, "si")) {
        strings.push({ text: currentText ?? "", richText: currentRichText });
        currentText = null;
        currentRichText = false;
      }
      continue;
    }
    if (token.type !== "start-element") continue;
    const parent = stack[stack.length - 1];
    if (stack.length === 0) {
      if (
        rootSeen
        || token.name.localName !== "sst"
        || !isSpreadsheetMlNamespace(token.name.namespaceUri)
      ) {
        invalidFile("The shared-strings part has an invalid root element.");
      }
      rootSeen = true;
    } else if (isSpreadsheetMlNamespace(token.name.namespaceUri)) {
      if (
        token.name.localName === "si"
        && isSpreadsheetParent(parent, "sst")
      ) {
        currentText = "";
        currentRichText = false;
      } else if (currentText !== null && token.name.localName === "r") {
        currentRichText = true;
      } else if (
        currentText !== null
        && token.name.localName === "t"
        && (
          isSpreadsheetParent(parent, "si")
          || isSpreadsheetParent(parent, "r")
        )
      ) {
        captureText = true;
      }
    }
    stack.push({
      localName: token.name.localName,
      namespaceUri: token.name.namespaceUri,
    });
  }
  if (!rootSeen) invalidFile("The shared-strings part is empty.");
  return strings;
}

function parseCellReference(reference: string): { row: number; col: number } {
  const coord = labelToCoord(reference.replace(/\$/g, ""));
  if (
    !coord
    || coord.row < 0
    || coord.row >= MAX_XLSX_ROWS
    || coord.col < 0
    || coord.col >= MAX_XLSX_COLUMNS
  ) {
    return invalidFile(`The cell reference is invalid: ${JSON.stringify(reference)}.`);
  }
  return coord;
}

function parseRangeReference(reference: string): XlsxCoreMergeRecord {
  const [startText, endText, extra] = reference.split(":");
  if (!startText || !endText || extra !== undefined) {
    return invalidFile(`The range reference is invalid: ${JSON.stringify(reference)}.`);
  }
  const start = parseCellReference(startText);
  const end = parseCellReference(endText);
  if (start.row > end.row || start.col > end.col) {
    return invalidFile(`The range reference is reversed: ${JSON.stringify(reference)}.`);
  }
  return { start, end };
}

function parseCellOrRangeReference(reference: string): XlsxCoreMergeRecord {
  if (reference.includes(":")) return parseRangeReference(reference);
  const coord = parseCellReference(reference);
  return { start: coord, end: coord };
}

function rangeContains(
  range: XlsxCoreMergeRecord,
  row: number,
  col: number,
): boolean {
  return row >= range.start.row
    && row <= range.end.row
    && col >= range.start.col
    && col <= range.end.col;
}

function projectedCellCount(range: XlsxCoreMergeRecord): number {
  return (range.end.row - range.start.row + 1) * (range.end.col - range.start.col + 1);
}

function parseFormulaKind(value: string | undefined): XlsxCoreFormulaKind {
  if (value === undefined || value === "normal") return "ordinary";
  if (value === "shared") return "shared";
  if (value === "array") return "array";
  if (value === "dataTable") return "data-table";
  return "ordinary";
}

function parseErrorValue(value: string): XlsxCoreCellValue {
  if (!/^#[A-Z0-9/?!]+$/.test(value)) {
    return invalidFile(`The cell error value is invalid: ${JSON.stringify(value)}.`);
  }
  return { kind: "error", value };
}

function parseCellValue(
  cell: MutableCell,
  sharedStrings: readonly SharedStringEntry[],
): XlsxCoreCellValue | undefined {
  if (cell.type === "inlineStr") {
    return { kind: "string", value: cell.inlineText, ...(cell.richInlineText ? { richText: true } : {}) };
  }
  if (!cell.valueSeen) return undefined;
  switch (cell.type) {
    case "s": {
      const index = parseUnsignedInteger(cell.valueText, "The shared-string index");
      const shared = index === undefined ? undefined : sharedStrings[index];
      if (!shared) return invalidFile("A cell references a missing shared string.");
      return { kind: "string", value: shared.text, ...(shared.richText ? { richText: true } : {}) };
    }
    case "str":
      return { kind: "string", value: cell.valueText };
    case "b":
      if (cell.valueText === "1" || cell.valueText === "true") {
        return { kind: "boolean", value: true };
      }
      if (cell.valueText === "0" || cell.valueText === "false") {
        return { kind: "boolean", value: false };
      }
      return invalidFile("A boolean cell contains an invalid value.");
    case "e":
      return parseErrorValue(cell.valueText);
    case "d": {
      const timestamp = Date.parse(cell.valueText);
      if (!Number.isFinite(timestamp)) return invalidFile("A date cell contains an invalid value.");
      return { kind: "date", value: new Date(timestamp).toISOString() };
    }
    case "n":
    case "": {
      if (cell.valueText === "") return undefined;
      const value = Number(cell.valueText);
      if (!Number.isFinite(value)) return invalidFile("A numeric cell contains an invalid value.");
      return { kind: "number", value };
    }
    default:
      return invalidFile(`The cell data type is unsupported: ${JSON.stringify(cell.type)}.`);
  }
}

function finishCell(
  cell: MutableCell,
  sharedStrings: readonly SharedStringEntry[],
  warnings: WarningBag,
  sheetName: string,
  styleCount: number,
  dynamicArrayMetadataIndexes: ReadonlySet<number>,
): XlsxCoreCellRecord | null {
  const value = parseCellValue(cell, sharedStrings);
  if (value?.kind === "string" && value.richText) {
    warnings.add("rich-text", "Rich text is imported as plain text.", sheetName);
  }
  if ((cell.styleIndex ?? 0) >= styleCount) {
    invalidFile("A cell references a missing cell style.");
  }
  if (!value && !cell.formulaSeen && cell.styleIndex === undefined) return null;

  const formulaKind = cell.formulaKind === "array"
    && cell.metadataIndex !== undefined
    && dynamicArrayMetadataIndexes.has(cell.metadataIndex)
    ? "dynamic-array"
    : cell.formulaKind;
  const formula = cell.formulaSeen
    ? {
        kind: formulaKind,
        expression: (
          formulaKind === "shared"
          || formulaKind === "data-table"
        ) && cell.formulaText.length === 0
          ? null
        : normalizeSpreadsheetFormula(cell.formulaText),
        ...(cell.formulaReference ? { reference: cell.formulaReference } : {}),
        ...(cell.formulaSharedIndex !== undefined
          ? { sharedIndex: cell.formulaSharedIndex }
          : {}),
      }
    : undefined;
  return {
    row: cell.row,
    col: cell.col,
    ...(value ? { value } : {}),
    ...(formula ? { formula } : {}),
    ...(cell.styleIndex !== undefined ? { styleIndex: cell.styleIndex } : {}),
  };
}

function resolveFormulaFamilies(
  cells: readonly XlsxCoreCellRecord[],
): XlsxCoreCellRecord[] {
  const sharedAnchors = new Map<number, {
    cell: XlsxCoreCellRecord;
    expression: string;
    range: XlsxCoreMergeRecord;
  }>();
  for (const cell of cells) {
    const formula = cell.formula;
    if (formula?.kind !== "shared") continue;
    if (formula.sharedIndex === undefined) {
      invalidFile("A shared formula is missing its shared group index.");
    }
    if (formula.expression === null) continue;
    if (!formula.reference) invalidFile("A shared formula anchor is missing its range.");
    const range = parseCellOrRangeReference(formula.reference);
    if (cell.row !== range.start.row || cell.col !== range.start.col) {
      invalidFile("A shared formula anchor is not the top-left cell of its range.");
    }
    if (sharedAnchors.has(formula.sharedIndex)) {
      invalidFile("A worksheet contains duplicate shared formula anchors.");
    }
    sharedAnchors.set(formula.sharedIndex, {
      cell,
      expression: formula.expression,
      range,
    });
  }

  const resolved = cells.map((cell): XlsxCoreCellRecord => {
    const formula = cell.formula;
    if (formula?.kind !== "shared") return cell;
    const anchor = formula.sharedIndex === undefined
      ? undefined
      : sharedAnchors.get(formula.sharedIndex);
    if (!anchor) invalidFile("A shared formula references a missing anchor.");
    if (!rangeContains(anchor.range, cell.row, cell.col)) {
      invalidFile("A shared formula cell is outside its anchor range.");
    }
    const expression = translateFormulaReferences(
      `=${anchor.expression}`,
      cell.row - anchor.cell.row,
      cell.col - anchor.cell.col,
    ).slice(1);
    return {
      ...cell,
      formula: { kind: "ordinary", expression },
    };
  });

  const occupiedArrayCells = new Set<string>();
  let projectedCells = 0;
  for (const cell of resolved) {
    const formula = cell.formula;
    if (formula?.kind !== "array" && formula?.kind !== "dynamic-array") continue;
    if (formula.expression === null || formula.expression.length === 0) {
      invalidFile("An array formula anchor is missing its expression.");
    }
    if (!formula.reference) invalidFile("An array formula anchor is missing its range.");
    const range = parseCellOrRangeReference(formula.reference);
    if (cell.row !== range.start.row || cell.col !== range.start.col) {
      invalidFile("An array formula anchor is not the top-left cell of its range.");
    }
    projectedCells += projectedCellCount(range);
    if (projectedCells > MAX_PROJECTED_FORMULA_CELLS) {
      throw new XlsxWorkbookFormatError(
        "file-too-large",
        "Array formula ranges exceed the supported projected-cell limit.",
      );
    }
    for (let row = range.start.row; row <= range.end.row; row++) {
      for (let col = range.start.col; col <= range.end.col; col++) {
        const key = `${row},${col}`;
        if (occupiedArrayCells.has(key)) invalidFile("Array formula ranges overlap.");
        occupiedArrayCells.add(key);
      }
    }
  }
  for (const cell of resolved) {
    if (!cell.formula || cell.formula.kind === "array" || cell.formula.kind === "dynamic-array") {
      continue;
    }
    if (occupiedArrayCells.has(`${cell.row},${cell.col}`)) {
      invalidFile("An array formula range contains another formula anchor.");
    }
  }
  return resolved;
}

function addWorksheetFeatureWarning(
  localName: string,
  warnings: WarningBag,
  sheetName: string,
): void {
  if (localName === "conditionalFormatting") {
    warnings.add("conditional-formats", "Conditional formats are not imported by the first-party core codec yet.", sheetName);
  } else if (localName === "dataValidations") {
    warnings.add("data-validation", "Data validation is not imported by the first-party core codec yet.", sheetName);
  } else if (localName === "hyperlinks") {
    warnings.add("hyperlinks", "Hyperlinks are imported as plain cell values in the first-party core codec.", sheetName);
  } else if (localName === "tableParts" || localName === "autoFilter") {
    warnings.add("tables-and-filters", "Tables and filters are not imported by the first-party core codec yet.", sheetName);
  } else if (localName === "drawing" || localName === "picture") {
    warnings.add("sheet-objects", "Drawings are not imported by the first-party core codec yet.", sheetName);
  } else if (
    localName === "printOptions"
    || localName === "pageMargins"
    || localName === "pageSetup"
    || localName === "headerFooter"
    || localName === "rowBreaks"
    || localName === "colBreaks"
  ) {
    warnings.add("print-settings", "Print settings are not imported by the first-party core codec yet.", sheetName);
  } else if (localName === "sheetProtection") {
    warnings.add("unsupported-content", "Worksheet protection is not imported by the first-party core codec yet.", sheetName);
  }
}

function parseWorksheetPart(
  bytes: Uint8Array,
  name: string,
  visibility: XlsxCoreSheetVisibility,
  sharedStrings: readonly SharedStringEntry[],
  styleCount: number,
  dynamicArrayMetadataIndexes: ReadonlySet<number>,
  warnings: WarningBag,
): XlsxCoreWorksheetRecord {
  const cells: XlsxCoreCellRecord[] = [];
  const merges: XlsxCoreMergeRecord[] = [];
  const columns: XlsxCoreColumnDimensionRecord[] = [];
  const rows: XlsxCoreRowDimensionRecord[] = [];
  const seenCells = new Set<string>();
  const seenRows = new Set<number>();
  const stack: ElementFrame[] = [];
  let rootSeen = false;
  let sheetDataSeen = false;
  let showGridlines = true;
  let frozenRows = 0;
  let frozenColumns = 0;
  let nextRow = 0;
  let currentRow = -1;
  let nextColumn = 0;
  let currentCell: MutableCell | null = null;
  let capture: "formula" | "value" | "inline" | null = null;

  for (const token of tokenizeXml(bytes)) {
    if (token.type === "text" || token.type === "cdata") {
      if (currentCell && capture === "formula") currentCell.formulaText += token.value;
      if (currentCell && capture === "value") currentCell.valueText += token.value;
      if (currentCell && capture === "inline") currentCell.inlineText += token.value;
      continue;
    }
    if (token.type === "end-element") {
      const ended = stack.pop();
      if (
        isSpreadsheetParent(ended, "f")
        || isSpreadsheetParent(ended, "v")
        || isSpreadsheetParent(ended, "t")
      ) capture = null;
      if (isSpreadsheetParent(ended, "c") && currentCell) {
        const record = finishCell(
          currentCell,
          sharedStrings,
          warnings,
          name,
          styleCount,
          dynamicArrayMetadataIndexes,
        );
        if (record) {
          const key = `${record.row},${record.col}`;
          if (seenCells.has(key)) invalidFile(`Worksheet ${JSON.stringify(name)} contains a duplicate cell.`);
          seenCells.add(key);
          cells.push(record);
        }
        nextColumn = currentCell.col + 1;
        currentCell = null;
      }
      continue;
    }
    if (token.type !== "start-element") continue;

    const parent = stack[stack.length - 1];
    if (stack.length === 0) {
      if (
        rootSeen
        || token.name.localName !== "worksheet"
        || !isSpreadsheetMlNamespace(token.name.namespaceUri)
      ) {
        invalidFile(`Worksheet ${JSON.stringify(name)} has an invalid root element.`);
      }
      rootSeen = true;
    } else if (isSpreadsheetMlNamespace(token.name.namespaceUri)) {
      if (token.name.localName === "sheetData" && isSpreadsheetParent(parent, "worksheet")) {
        if (sheetDataSeen) invalidFile("A worksheet contains more than one sheetData element.");
        sheetDataSeen = true;
      } else if (token.name.localName === "sheetView") {
        showGridlines = parseBoolean(attribute(token, "showGridLines"), true);
      } else if (token.name.localName === "pane") {
        const state = attribute(token, "state");
        if (state === "frozen" || state === "frozenSplit") {
          frozenColumns = parsePaneSplit(
            attribute(token, "xSplit"),
            "The frozen-column count",
            MAX_XLSX_COLUMNS,
          );
          frozenRows = parsePaneSplit(
            attribute(token, "ySplit"),
            "The frozen-row count",
            MAX_XLSX_ROWS,
          );
        } else if (state === "split") {
          warnings.add("unsupported-content", "Split panes are not imported.", name);
        }
      } else if (token.name.localName === "row" && isSpreadsheetParent(parent, "sheetData")) {
        const serializedRow = parseUnsignedInteger(attribute(token, "r"), "The row index", {
          minimum: 1,
          maximum: MAX_XLSX_ROWS,
        });
        currentRow = serializedRow === undefined ? nextRow : serializedRow - 1;
        if (seenRows.has(currentRow)) invalidFile("A worksheet contains a duplicate row.");
        seenRows.add(currentRow);
        nextRow = currentRow + 1;
        nextColumn = 0;
        const height = parseNonNegativeNumber(attribute(token, "ht"), "A row height");
        const hidden = parseBoolean(attribute(token, "hidden"), false);
        if (height !== undefined || hidden) {
          rows.push({
            index: currentRow,
            ...(height !== undefined ? { height } : {}),
            ...(hidden ? { hidden: true } : {}),
          });
        }
        if (attribute(token, "outlineLevel") !== undefined) {
          warnings.add("dimensions-approximated", "Worksheet row groups are not imported by the first-party core codec yet.", name);
        }
      } else if (token.name.localName === "c" && isSpreadsheetParent(parent, "row")) {
        if (currentRow < 0) invalidFile("A worksheet cell appears outside a row.");
        if (currentCell) invalidFile("A worksheet cell cannot contain another cell.");
        const reference = attribute(token, "r");
        const coord = reference ? parseCellReference(reference) : { row: currentRow, col: nextColumn };
        if (coord.row !== currentRow) invalidFile("A cell reference does not match its containing row.");
        const styleIndex = parseUnsignedInteger(attribute(token, "s"), "The cell style index");
        const metadataIndex = parseUnsignedInteger(
          attribute(token, "cm"),
          "The cell metadata index",
          { minimum: 1 },
        );
        currentCell = {
          row: coord.row,
          col: coord.col,
          type: attribute(token, "t") ?? "",
          ...(styleIndex !== undefined ? { styleIndex } : {}),
          ...(metadataIndex !== undefined ? { metadataIndex } : {}),
          formulaKind: "ordinary",
          formulaSeen: false,
          formulaText: "",
          valueSeen: false,
          valueText: "",
          inlineText: "",
          richInlineText: false,
        };
      } else if (currentCell && token.name.localName === "f" && isSpreadsheetParent(parent, "c")) {
        if (currentCell.formulaSeen) invalidFile("A cell contains more than one formula element.");
        currentCell.formulaSeen = true;
        currentCell.formulaKind = parseFormulaKind(attribute(token, "t"));
        currentCell.formulaReference = attribute(token, "ref");
        currentCell.formulaSharedIndex = parseUnsignedInteger(
          attribute(token, "si"),
          "The shared-formula index",
        );
        capture = "formula";
      } else if (currentCell && token.name.localName === "v" && isSpreadsheetParent(parent, "c")) {
        if (currentCell.valueSeen) invalidFile("A cell contains more than one value element.");
        currentCell.valueSeen = true;
        capture = "value";
      } else if (
        currentCell
        && token.name.localName === "r"
        && hasSpreadsheetAncestor(stack, "is")
      ) {
        currentCell.richInlineText = true;
      } else if (
        currentCell
        && token.name.localName === "t"
        && hasSpreadsheetAncestor(stack, "is")
        && (
          isSpreadsheetParent(parent, "is")
          || isSpreadsheetParent(parent, "r")
        )
      ) {
        capture = "inline";
      } else if (
        token.name.localName === "mergeCell"
        && isSpreadsheetParent(parent, "mergeCells")
      ) {
        const reference = attribute(token, "ref");
        if (!reference) invalidFile("A merged-cell entry is missing its range.");
        merges.push(parseRangeReference(reference));
      } else if (token.name.localName === "col" && isSpreadsheetParent(parent, "cols")) {
        const min = parseUnsignedInteger(attribute(token, "min"), "A column range start", {
          minimum: 1,
          maximum: MAX_XLSX_COLUMNS,
        });
        const max = parseUnsignedInteger(attribute(token, "max"), "A column range end", {
          minimum: 1,
          maximum: MAX_XLSX_COLUMNS,
        });
        if (min === undefined || max === undefined || min > max) {
          invalidFile("A worksheet contains an invalid column range.");
        }
        const width = parseNonNegativeNumber(attribute(token, "width"), "A column width");
        const hidden = parseBoolean(attribute(token, "hidden"), false);
        if (width !== undefined || hidden) {
          columns.push({
            min: min - 1,
            max: max - 1,
            ...(width !== undefined ? { width } : {}),
            ...(hidden ? { hidden: true } : {}),
          });
        }
        if (attribute(token, "outlineLevel") !== undefined) {
          warnings.add("dimensions-approximated", "Worksheet column groups are not imported by the first-party core codec yet.", name);
        }
      }
      addWorksheetFeatureWarning(token.name.localName, warnings, name);
    }
    stack.push({
      localName: token.name.localName,
      namespaceUri: token.name.namespaceUri,
    });
  }

  if (!rootSeen) invalidFile(`Worksheet ${JSON.stringify(name)} is empty.`);
  if (!sheetDataSeen) invalidFile(`Worksheet ${JSON.stringify(name)} has no sheetData element.`);
  cells.sort((left, right) => left.row - right.row || left.col - right.col);
  const resolvedCells = resolveFormulaFamilies(cells);
  return {
    name,
    visibility,
    showGridlines,
    frozenRows,
    frozenColumns,
    columns,
    rows,
    cells: resolvedCells,
    merges,
  };
}

function relationshipKind(type: string): string {
  return type.slice(type.lastIndexOf("/") + 1);
}

function addWorkbookRelationshipWarnings(
  relationshipTypes: readonly string[],
  warnings: WarningBag,
): void {
  for (const type of relationshipTypes) {
    const kind = relationshipKind(type);
    if (kind === "externalLink" || kind === "connections") {
      warnings.add("external-links", "External workbook links are not imported by the first-party core codec yet.");
    } else if (kind === "pivotCacheDefinition") {
      warnings.add("pivot-tables", "PivotTables are not imported by the first-party core codec yet.");
    } else if (kind === "vbaProject") {
      warnings.add("macros", "Macros are not imported by the first-party core codec.");
    }
  }
}

function addWorksheetRelationshipWarnings(
  relationshipTypes: readonly string[],
  warnings: WarningBag,
  sheetName: string,
): void {
  for (const type of relationshipTypes) {
    const kind = relationshipKind(type);
    if (kind === "comments" || kind === "threadedComment" || kind === "legacyDrawing") {
      warnings.add("notes", "Cell notes and comments are not imported by the first-party core codec yet.", sheetName);
    } else if (kind === "hyperlink") {
      warnings.add("hyperlinks", "Hyperlinks are imported as plain cell values in the first-party core codec.", sheetName);
    } else if (kind === "table") {
      warnings.add("tables-and-filters", "Tables are not imported by the first-party core codec yet.", sheetName);
    } else if (kind === "drawing" || kind === "image") {
      warnings.add("sheet-objects", "Drawings are not imported by the first-party core codec yet.", sheetName);
    } else if (kind === "printerSettings") {
      warnings.add("print-settings", "Printer settings are not imported by the first-party core codec yet.", sheetName);
    }
  }
}

export function decodeXlsxCoreWorkbook(pkg: OoxmlPackage): DecodedXlsxCoreWorkbook {
  const warnings = new WarningBag();
  let graph: ReturnType<typeof readOoxmlPackageGraph>;
  try {
    graph = readOoxmlPackageGraph(pkg);
  } catch (cause) {
    throw new XlsxWorkbookFormatError(
      "invalid-file",
      cause instanceof Error ? cause.message : "The XLSX package graph is invalid.",
    );
  }

  const rootRelationships = graph.relationshipsBySource.get(null)?.relationships ?? [];
  const officeDocumentRelationships = rootRelationships.filter(
    (relationship) => relationshipKind(relationship.type) === "officeDocument",
  );
  if (officeDocumentRelationships.length !== 1) {
    invalidFile("The XLSX package must contain exactly one office-document relationship.");
  }
  const workbookTarget = officeDocumentRelationships[0]?.resolvedTarget;
  if (!workbookTarget || workbookTarget.fragment !== null) {
    invalidFile("The office-document relationship has an invalid target.");
  }
  const workbookBytes = pkg.parts.get(workbookTarget.partName);
  if (!workbookBytes) invalidFile("The workbook part is missing.");

  const parsedWorkbook = parseWorkbookPart(workbookBytes, warnings);
  const workbookRelationships = graph.relationshipsBySource.get(workbookTarget.partName);
  if (!workbookRelationships) invalidFile("The workbook relationships part is missing.");
  addWorkbookRelationshipWarnings(
    workbookRelationships.relationships.map((relationship) => relationship.type),
    warnings,
  );
  const relationshipById = new Map(
    workbookRelationships.relationships.map((relationship) => [relationship.id, relationship]),
  );
  const sharedStringRelationships = workbookRelationships.relationships.filter(
    (relationship) => relationshipKind(relationship.type) === "sharedStrings",
  );
  if (sharedStringRelationships.length > 1) {
    invalidFile("The workbook contains more than one shared-strings relationship.");
  }
  const styleRelationships = workbookRelationships.relationships.filter(
    (relationship) => relationshipKind(relationship.type) === "styles",
  );
  if (styleRelationships.length > 1) {
    invalidFile("The workbook contains more than one styles relationship.");
  }
  const themeRelationships = workbookRelationships.relationships.filter(
    (relationship) => relationshipKind(relationship.type) === "theme",
  );
  if (themeRelationships.length > 1) {
    invalidFile("The workbook contains more than one theme relationship.");
  }
  const metadataRelationships = workbookRelationships.relationships.filter(
    (relationship) => relationshipKind(relationship.type) === "sheetMetadata",
  );
  if (metadataRelationships.length > 1) {
    invalidFile("The workbook contains more than one sheet-metadata relationship.");
  }
  let dynamicArrayMetadataIndexes: ReadonlySet<number> = new Set();
  const metadataTarget = metadataRelationships[0]?.resolvedTarget;
  if (metadataTarget) {
    if (metadataTarget.fragment !== null) invalidFile("The sheet-metadata relationship contains a fragment.");
    const bytes = pkg.parts.get(metadataTarget.partName);
    if (!bytes) invalidFile("The workbook metadata part is missing.");
    dynamicArrayMetadataIndexes = parseDynamicArrayMetadata(bytes);
  }
  let styles: XlsxCoreStyleRecord[] = [{}];
  const themeTarget = themeRelationships[0]?.resolvedTarget;
  if (themeRelationships.length === 1 && !themeTarget) {
    invalidFile("The workbook theme relationship must target an internal part.");
  }
  const theme = themeTarget
    ? (() => {
        if (themeTarget.fragment !== null) {
          invalidFile("The workbook theme relationship contains a fragment.");
        }
        const bytes = pkg.parts.get(themeTarget.partName);
        if (!bytes) invalidFile("The workbook theme part is missing.");
        return parseSpreadsheetMlTheme(bytes, warnings);
      })()
    : undefined;
  const stylesTarget = styleRelationships[0]?.resolvedTarget;
  if (stylesTarget) {
    if (stylesTarget.fragment !== null) invalidFile("The styles relationship contains a fragment.");
    const bytes = pkg.parts.get(stylesTarget.partName);
    if (!bytes) invalidFile("The styles part is missing.");
    styles = parseSpreadsheetMlStyles(bytes, warnings, theme);
  }
  let sharedStrings: SharedStringEntry[] = [];
  const sharedStringsTarget = sharedStringRelationships[0]?.resolvedTarget;
  if (sharedStringsTarget) {
    if (sharedStringsTarget.fragment !== null) invalidFile("The shared-strings relationship contains a fragment.");
    const bytes = pkg.parts.get(sharedStringsTarget.partName);
    if (!bytes) invalidFile("The shared-strings part is missing.");
    sharedStrings = parseSharedStrings(bytes);
  }

  const sheets: XlsxCoreWorksheetRecord[] = [];
  const usedTargets = new Set<string>();
  for (const descriptor of parsedWorkbook.sheets) {
    const relationship = relationshipById.get(descriptor.relationshipId);
    if (
      !relationship
      || relationshipKind(relationship.type) !== "worksheet"
      || !relationship.resolvedTarget
      || relationship.resolvedTarget.fragment !== null
    ) {
      invalidFile(`Worksheet ${JSON.stringify(descriptor.name)} has an invalid relationship.`);
    }
    const target = relationship.resolvedTarget.partName;
    if (usedTargets.has(target)) invalidFile("Multiple workbook sheets target the same worksheet part.");
    usedTargets.add(target);
    const bytes = pkg.parts.get(target);
    if (!bytes) invalidFile(`Worksheet ${JSON.stringify(descriptor.name)} is missing its part.`);
    addWorksheetRelationshipWarnings(
      (graph.relationshipsBySource.get(target)?.relationships ?? [])
        .map((candidate) => candidate.type),
      warnings,
      descriptor.name,
    );
    sheets.push(parseWorksheetPart(
      bytes,
      descriptor.name,
      descriptor.visibility,
      sharedStrings,
      styles.length,
      dynamicArrayMetadataIndexes,
      warnings,
    ));
  }

  return {
    workbook: {
      dateSystem: parsedWorkbook.dateSystem,
      calculationMode: parsedWorkbook.calculationMode,
      fullCalculationOnLoad: parsedWorkbook.fullCalculationOnLoad,
      styles,
      sheets,
      ...(parsedWorkbook.definedNames.length > 0
        ? { definedNames: parsedWorkbook.definedNames }
        : {}),
    },
    warnings: warnings.values(),
  };
}
