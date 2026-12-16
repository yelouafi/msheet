import {dateGroupFields, isFilterDateGroup} from "./filter-date-groups";
import type {XlsxCoreFilterDateGroupRecord} from "./xlsx-core-records";
import {readXstringAttribute, readXstringText} from "./spreadsheetml-xstring";
import {tokenizeXml, forbiddenCharacterReplacementCount} from "./spreadsheetml-xml";
import type {ColorSpec} from "@msheet/color";
import type {XlsxCoreConcreteStyleRecord, XlsxCoreCustomTableStyleRecord} from "./xlsx-core-records";
import {spreadsheetMlColorTheme} from "./spreadsheetml-theme";
import {parseSpreadsheetMlCustomTableStyles} from "./spreadsheetml-styles";
import {
  labelToCoord,
  normalizeXlsxTimestamp,
  translateXlsxFormulaReferences as translateFormulaReferences,
} from "./spreadsheet-primitives";
import {
  readOoxmlPackageGraph,
  relationshipPartNameForSource,
  type OoxmlPackage,
  type XmlStartElementToken,
} from "@msheet/ooxml";
import type {
  DecodedXlsxCoreWorkbook,
  XlsxCoreAutoFilterRecord,
  XlsxCoreCalculationMode,
  XlsxCoreCellRecord,
  XlsxCoreCellValue,
  XlsxCoreCommentPersonRecord,
  XlsxCoreColumnDimensionRecord,
  XlsxCoreCustomFilterOperator,
  XlsxCoreFilterCriterionRecord,
  XlsxCoreDefinedNameRecord,
  XlsxCoreFormulaKind,
  XlsxCoreImageContentType,
  XlsxCoreMergeRecord,
  XlsxCoreRowDimensionRecord,
  XlsxCoreSheetVisibility,
  XlsxCoreStyleRecord,
  XlsxCoreTableColumnRecord,
  XlsxCoreTableRecord,
  XlsxCoreTableTotalFunction,
  XlsxCoreWorksheetRecord,
} from "./xlsx-core-records";
import { normalizeSpreadsheetFormula } from "./spreadsheetml-formulas";
import { parseSpreadsheetMlConditionalFormats } from "./spreadsheetml-conditional-formats";
import { parseSpreadsheetMlDataValidations } from "./spreadsheetml-data-validations";
import { parseSpreadsheetMlHyperlinks } from "./spreadsheetml-hyperlinks";
import { parseSpreadsheetMlDrawing } from "./spreadsheetml-drawings";
import { parseSpreadsheetMlChart } from "./spreadsheetml-charts";
import {
  inspectLegacyNoteVml,
  parseSpreadsheetMlComments,
} from "./spreadsheetml-comments";
import {
  parseSpreadsheetMlCommentPersons,
  parseSpreadsheetMlThreadedComments,
} from "./spreadsheetml-threaded-comments";
import {
  applySpreadsheetMlPrintDefinedNames,
  parseSpreadsheetMlPrintSettings,
} from "./spreadsheetml-print-settings";
import { parseSpreadsheetMlWorksheetProtection } from "./spreadsheetml-protection";
import {
  parseSpreadsheetMlCustomColors,
  parseSpreadsheetMlDifferentialStyles,
  parseSpreadsheetMlNumberFormats,
  parseSpreadsheetMlStyles,
} from "./spreadsheetml-styles";
import {
  parseSpreadsheetMlPivotCacheDefinition,
  parseSpreadsheetMlPivotCacheRecords,
  parseSpreadsheetMlPivotTableDefinition,
  type ParsedSpreadsheetMlPivotCache,
  pivotNameKey,
} from "./spreadsheetml-pivot-tables";
import { parseDynamicArrayMetadata } from "./spreadsheetml-metadata";
import {
  parseSpreadsheetMlTheme,
  resolveSpreadsheetMlColor,
  type SpreadsheetMlColorSpec,
  type SpreadsheetMlTheme,
} from "./spreadsheetml-theme";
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
const MAX_UNSIGNED_INT = 4_294_967_295;
const MAX_PIVOT_CACHES = 16_384;

interface WorkbookSheetDescriptor {
  name: string;
  relationshipId: string;
  visibility: XlsxCoreSheetVisibility;
}

interface WorkbookPivotCacheDescriptor {
  cacheId: number;
  relationshipId: string;
}

interface ParsedWorkbookPart {
  calculationMode: XlsxCoreCalculationMode;
  dateSystem: "1900" | "1904";
  definedNames: XlsxCoreDefinedNameRecord[];
  fullCalculationOnLoad: boolean;
  pivotCaches: WorkbookPivotCacheDescriptor[];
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

interface ParsedWorksheetPart {
  worksheet: XlsxCoreWorksheetRecord;
  tableRelationshipIds: string[];
  drawingRelationshipId?: string;
  legacyDrawingRelationshipId?: string;
}

interface MutableTableColumn {
  id: number;
  name: string;
  totalFunction?: XlsxCoreTableTotalFunction;
  calculatedFormula: string;
  totalFormula: string;
  calculatedFormulaSeen: boolean;
  totalFormulaSeen: boolean;
}

interface MutableAutoFilter {
  hiddenButtonColumns?: Set<number>;
  seenColumns?: Set<number>;
  unsupportedColumns?: Array<NonNullable<XlsxCoreAutoFilterRecord["unsupportedColumns"]>[number]>;
  range: XlsxCoreAutoFilterRecord["range"];
  columns: Array<{ col: number; criterion: XlsxCoreFilterCriterionRecord }>;
  sort?: XlsxCoreAutoFilterRecord["sort"];
  currentColumn?: {
    col: number;
    criterion?: XlsxCoreFilterCriterionRecord;
    calendarType?: string;
    hasDateGroups?: boolean;
    criterionTypes?: number;
    unsupported?: NonNullable<XlsxCoreAutoFilterRecord["unsupportedColumns"]>[number]["kinds"][number][];
  };
}

class WarningBag {
  private readonly warnings = new Map<string, XlsxCompatibilityWarning>();

  add(code: XlsxCompatibilityWarningCode, message: string, sheetName?: string): void {
    // Keep unresolved theme loss visible alongside conversion/other style losses,
    // still bounded to one warning of each category per code and scope.
    const unresolvedTheme = message.includes("theme-linked") && message.includes("could not be resolved");
    const key = `${code}:${sheetName ?? "workbook"}${unresolvedTheme ? ":unresolved-theme" : ""}`;
    if (!this.warnings.has(key)) {
      this.warnings.set(key, {
        code,
        message,
        ...(sheetName ? { sheetName } : {}),
      });
    }
  }

  addPartWarning(partName: string, message: string, sheetName?: string): void {
    this.warnings.set(`part:${partName}:${message}`, {code: "unsupported-content", message, ...(sheetName ? {sheetName} : {})});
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
  return readXstringAttribute(token, localName, namespaceUri);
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

const CUSTOM_FILTER_OPERATORS = new Set<XlsxCoreCustomFilterOperator>([
  "equal",
  "notEqual",
  "greaterThan",
  "greaterThanOrEqual",
  "lessThan",
  "lessThanOrEqual",
]);

function setMutableFilterCriterion(
  filter: MutableAutoFilter,
  criterion: XlsxCoreFilterCriterionRecord,
): void {
  const column = filter.currentColumn;
  if (!column) invalidFile("An auto-filter criterion appears outside a filter column.");
  noteMutableCriterionType(filter);
  column.criterion = criterion;
}

function markUnsupportedFilter(filter: MutableAutoFilter,
  kind: NonNullable<XlsxCoreAutoFilterRecord["unsupportedColumns"]>[number]["kinds"][number]): void {
  const column = filter.currentColumn;
  if (!column) invalidFile("An auto-filter criterion appears outside a filter column.");
  const kinds = column.unsupported ??= [];
  if (!kinds.includes(kind)) kinds.push(kind);
}

function noteMutableCriterionType(filter: MutableAutoFilter): void {
  const column = filter.currentColumn;
  if (!column) invalidFile("An auto-filter criterion appears outside a filter column.");
  column.criterionTypes = (column.criterionTypes ?? 0) + 1;
  if (column.criterionTypes > 1) markUnsupportedFilter(filter, "multipleCriteria");
}

function parseAutoFilterChild(
  token: XmlStartElementToken,
  parent: ElementFrame | undefined,
  filter: MutableAutoFilter,
  warnings: WarningBag,
  sheetName: string,
  tableFilter = false,
): boolean {
  const localName = token.name.localName;
  if (filter.currentColumn && localName === "AlternateContent"
    && token.name.namespaceUri === "http://schemas.openxmlformats.org/markup-compatibility/2006") {
    // No extension Choices are implemented. A fallback can be empty, partial,
    // or describe a different predicate; never read its leaves as a criterion.
    markUnsupportedFilter(filter, "extension");
    return true;
  }
  if (!isSpreadsheetMlNamespace(token.name.namespaceUri)) return false;
  if (filter.currentColumn?.unsupported?.includes("extension")) return true;
  if (localName === "filterColumn" && isSpreadsheetParent(parent, "autoFilter")) {
    if (filter.currentColumn) invalidFile("An auto-filter column cannot contain another column.");
    const colId = parseUnsignedInteger(attribute(token, "colId"), "An auto-filter column id");
    if (colId === undefined || colId > filter.range.end.col - filter.range.start.col) {
      invalidFile("An auto-filter column id is outside its range.");
    }
    filter.currentColumn = { col: filter.range.start.col + colId };
    if (
      parseBoolean(attribute(token, "hiddenButton"), false)
      || attribute(token, "showButton") === "0"
      || attribute(token, "showButton") === "false"
    ) {
      (filter.hiddenButtonColumns ??= new Set()).add(colId);
      if (!tableFilter) warnings.add(
        "tables-and-filters",
        "Per-column filter-button visibility was normalized.",
        sheetName,
      );
    }
    return true;
  }
  if (localName === "filters" && isSpreadsheetParent(parent, "filterColumn")) {
    if (filter.currentColumn) filter.currentColumn.calendarType = attribute(token, "calendarType");
    setMutableFilterCriterion(filter, {
      kind: "values",
      values: [],
      includeBlank: parseBoolean(attribute(token, "blank"), false),
    });
    return true;
  }
  if (localName === "filter" && isSpreadsheetParent(parent, "filters")) {
    const criterion = filter.currentColumn?.criterion;
    const value = attribute(token, "val");
    if (criterion?.kind !== "values" || value === undefined) {
      invalidFile("A value filter is missing its filter value.");
    }
    (criterion.values as string[]).push(value);
    return true;
  }
  if (localName === "customFilters" && isSpreadsheetParent(parent, "filterColumn")) {
    setMutableFilterCriterion(filter, {
      kind: "custom",
      join: parseBoolean(attribute(token, "and"), false) ? "and" : "or",
      criteria: [],
    });
    return true;
  }
  if (localName === "customFilter" && isSpreadsheetParent(parent, "customFilters")) {
    const criterion = filter.currentColumn?.criterion;
    const operatorText = attribute(token, "operator") ?? "equal";
    const value = attribute(token, "val");
    if (
      criterion?.kind !== "custom"
      || !CUSTOM_FILTER_OPERATORS.has(operatorText as XlsxCoreCustomFilterOperator)
      || value === undefined
    ) invalidFile("A custom filter contains an invalid operator or value.");
    if (criterion.criteria.length >= 2) {
      markUnsupportedFilter(filter, "extraComparisons");
      return true;
    }
    (criterion.criteria as Array<{ operator: XlsxCoreCustomFilterOperator; value: string }>).push({
      operator: operatorText as XlsxCoreCustomFilterOperator,
      value,
    });
    return true;
  }
  if (localName === "colorFilter" && isSpreadsheetParent(parent, "filterColumn")) {
    const differentialStyleIndex = parseUnsignedInteger(
      attribute(token, "dxfId"),
      "A color filter differential-style index",
    );
    if (differentialStyleIndex === undefined) {
      invalidFile("A color filter is missing its differential-style index.");
    }
    setMutableFilterCriterion(filter, {
      kind: "color",
      target: parseBoolean(attribute(token, "cellColor"), true) ? "fill" : "font",
      differentialStyleIndex,
    });
    return true;
  }
  if (localName === "sortCondition" && isSpreadsheetParent(parent, "sortState")) {
    if (filter.sort) {
      warnings.add(
        "tables-and-filters",
        "A multi-column sort was reduced to its first sort condition.",
        sheetName,
      );
      return true;
    }
    const reference = attribute(token, "ref");
    if (!reference) invalidFile("An auto-filter sort condition is missing its range.");
    const sortRange = parseCellOrRangeReference(reference);
    if (sortRange.start.col !== sortRange.end.col) {
      invalidFile("An auto-filter sort condition must target one column.");
    }
    const col = sortRange.start.col;
    if (col < filter.range.start.col || col > filter.range.end.col) {
      invalidFile("An auto-filter sort condition targets a column outside its range.");
    }
    const sortBy = attribute(token, "sortBy") ?? "value";
    if (sortBy === "value") {
      filter.sort = {
        kind: "value",
        col,
        order: parseBoolean(attribute(token, "descending"), false) ? "desc" : "asc",
      };
    } else if (sortBy === "cellColor" || sortBy === "fontColor") {
      const differentialStyleIndex = parseUnsignedInteger(
        attribute(token, "dxfId"),
        "A color sort differential-style index",
      );
      if (differentialStyleIndex === undefined) {
        invalidFile("A color sort is missing its differential-style index.");
      }
      filter.sort = {
        kind: "color",
        col,
        target: sortBy === "cellColor" ? "fill" : "font",
        differentialStyleIndex,
      };
    } else {
      warnings.add(
        "tables-and-filters",
        "An unsupported auto-filter sort mode was not imported.",
        sheetName,
      );
    }
    return true;
  }
  if (
    (localName === "dynamicFilter"
      || localName === "top10"
      || localName === "iconFilter")
    && isSpreadsheetParent(parent, "filterColumn")
  ) {
    markUnsupportedFilter(filter, localName === "dynamicFilter" ? "dynamic" : localName === "top10" ? "top10" : "icon");
    noteMutableCriterionType(filter);
    return true;
  }
  if (localName === "dateGroupItem" && isSpreadsheetParent(parent, "filters")) {
    const column = filter.currentColumn;
    if (column) column.hasDateGroups = true;
    const record: Record<string, unknown> = {grouping: attribute(token, "dateTimeGrouping")};
    for (const field of dateGroupFields) {
      const raw = attribute(token, field);
      if (raw !== undefined) record[field] = /^[+-]?\d+$/.test(raw) ? Number(raw) : NaN;
    }
    if (!isFilterDateGroup(record)) markUnsupportedFilter(filter, "dateGroup");
    else if (column?.criterion?.kind === "values") {
      const criterion = column.criterion;
      const groups = criterion.dateGroups ?? [];
      (groups as XlsxCoreFilterDateGroupRecord[]).push(record as unknown as XlsxCoreFilterDateGroupRecord);
      if (!criterion.dateGroups) column.criterion = {...criterion, dateGroups: groups};
    }
    return true;
  }
  return false;
}

function finishAutoFilterElement(
  ended: ElementFrame | undefined,
  filter: MutableAutoFilter | undefined,
): void {
  if (!filter) return;
  if (isSpreadsheetParent(ended, "filters")) {
    const column = filter.currentColumn;
    if (column?.hasDateGroups && column.calendarType !== undefined
      && !["none", "gregorian", "gregorianUs", "gregorianMeFrench", "gregorianArabic", "gregorianXlitEnglish", "gregorianXlitFrench"].includes(column.calendarType)) markUnsupportedFilter(filter, "calendar");
    return;
  }
  if (!isSpreadsheetParent(ended, "filterColumn")) return;
  const column = filter.currentColumn;
  if (column) {
    const seen = filter.seenColumns ??= new Set();
    if (seen.has(column.col)) invalidFile("An auto-filter contains duplicate filter-column metadata.");
    seen.add(column.col);
    if (column.unsupported?.length) {
      (filter.unsupportedColumns ??= []).push({col: column.col, kinds: column.unsupported});
    } else if (column.criterion) filter.columns.push({col: column.col, criterion: column.criterion});
  }
  filter.currentColumn = undefined;
}

function finalizeAutoFilter(filter: MutableAutoFilter): XlsxCoreAutoFilterRecord {
  return {
    range: filter.range,
    columns: filter.columns,
    ...(filter.unsupportedColumns?.length ? {unsupportedColumns: filter.unsupportedColumns} : {}),
    ...(filter.sort ? { sort: filter.sort } : {}),
  };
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
  const pivotCaches: WorkbookPivotCacheDescriptor[] = [];
  const pivotCacheIds = new Set<number>();
  let pivotCachesSeen = false;

  for (const token of tokenizeXml(bytes)) {
    if (token.type === "text" || token.type === "cdata") {
      if (currentDefinedName) currentDefinedName.expression += token.value;
      continue;
    }
    if (token.type === "end-element") {
      const ended = elementStack.pop();
      if (isSpreadsheetParent(ended, "definedName")) {
        if (!currentDefinedName) invalidFile("A workbook defined name is malformed.");
        const expression = readXstringText(ended, currentDefinedName.expression).trim();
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
        const name = attribute(token, "name");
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
      } else if (isSpreadsheetParent(parent, "workbook") && token.name.localName === "pivotCaches") {
        if (pivotCachesSeen) invalidFile("The workbook contains duplicate PivotCache collections.");
        pivotCachesSeen = true;
      } else if (isSpreadsheetParent(parent, "pivotCaches") && token.name.localName === "pivotCache") {
        const cacheId = parseUnsignedInteger(attribute(token, "cacheId"), "A PivotCache id", {
          maximum: MAX_UNSIGNED_INT,
        });
        const relationshipId = token.attributes.find((candidate) => (
          candidate.name.localName === "id"
          && isDocumentRelationshipsNamespace(candidate.name.namespaceUri)
        ))?.value;
        if (cacheId === undefined || !relationshipId) {
          invalidFile("A workbook PivotCache is missing its cache id or relationship id.");
        }
        if (pivotCacheIds.has(cacheId)) invalidFile("The workbook contains duplicate PivotCache ids.");
        pivotCacheIds.add(cacheId);
        pivotCaches.push({ cacheId, relationshipId });
        if (pivotCaches.length > MAX_PIVOT_CACHES) {
          throw new XlsxWorkbookFormatError("file-too-large", "The workbook contains too many PivotCaches.");
        }
      } else if (isSpreadsheetParent(parent, "workbook") && (
        token.name.localName === "externalReferences"
      )) {
        warnings.add(
          "external-links",
          "External links are not imported by the XLSX codec yet.",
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
      const normalizedName = definedName.name.normalize("NFC").toLowerCase();
      if (normalizedName !== "_xlnm.print_area" && normalizedName !== "_xlnm.print_titles") {
        invalidFile("The workbook contains duplicate defined names in the same scope.");
      }
    }
    definedNameKeys.add(key);
  }
  return { calculationMode, dateSystem, definedNames, fullCalculationOnLoad, pivotCaches, sheets };
}

function parseSharedStrings(bytes: Uint8Array): SharedStringEntry[] {
  const strings: SharedStringEntry[] = [];
  const stack: ElementFrame[] = [];
  let rootSeen = false;
  let currentText: string | null = null;
  let currentRichText = false;
  let captureText = false;
  let elementText = "";

  for (const token of tokenizeXml(bytes)) {
    if (token.type === "text" || token.type === "cdata") {
      if (captureText && currentText !== null) elementText += token.value;
      continue;
    }
    if (token.type === "end-element") {
      const ended = stack.pop();
      if (isSpreadsheetParent(ended, "t") && captureText) {
        currentText += readXstringText(ended, elementText);
        elementText = "";
        captureText = false;
      }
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
      const timestamp = normalizeXlsxTimestamp(cell.valueText);
      if (!timestamp) {
        return invalidFile("A date cell must contain a valid ISO-8601 date-time.");
      }
      return { kind: "date", value: timestamp };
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
    // Anchors already exist in the worksheet; only expansion beyond them is capped.
    projectedCells += projectedCellCount(range) - 1;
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
  if (localName === "picture") {
    warnings.add("sheet-objects", "Worksheet background pictures are not imported by the XLSX codec yet.", sheetName);
  }
}

function parseWorksheetTabColor(
  token: XmlStartElementToken,
  theme: SpreadsheetMlTheme | undefined,
  warnings: WarningBag,
  sheetName: string,
): string | undefined {
  const rgbText = attribute(token, "rgb");
  const rgb = rgbText?.trim() ?? "";
  if (rgbText !== undefined && !/^[0-9a-f]{6}([0-9a-f]{2})?$/i.test(rgb)) {
    invalidFile(`A worksheet tab color contains an invalid RGB value: ${JSON.stringify(rgb)}.`);
  }
  const themeText = attribute(token, "theme");
  const indexedText = attribute(token, "indexed");
  const automaticText = attribute(token, "auto");
  const tintText = attribute(token, "tint");
  const automatic = automaticText !== undefined
    ? parseBoolean(automaticText, false)
    : false;
  const sourceCount = Number(rgbText !== undefined)
    + Number(themeText !== undefined)
    + Number(indexedText !== undefined)
    + Number(automatic);
  if (sourceCount > 1) invalidFile("A worksheet tab color defines multiple color sources.");
  let tint: number | undefined;
  if (tintText !== undefined) {
    tint = Number(tintText);
    if (!Number.isFinite(tint) || tint < -1 || tint > 1) {
      invalidFile("A worksheet tab color tint must be between -1 and 1.");
    }
  }
  const color: SpreadsheetMlColorSpec | undefined = sourceCount === 0 && tint === undefined
    ? undefined
    : {
        ...(rgb ? { rgb: `#${rgb.slice(-6).toLowerCase()}` } : {}),
        ...(themeText !== undefined
          ? { theme: parseUnsignedInteger(themeText, "A worksheet tab theme-color index") }
          : {}),
        ...(indexedText !== undefined
          ? { indexed: parseUnsignedInteger(indexedText, "A worksheet tab indexed-color index") }
          : {}),
        ...(automatic ? { automatic: true } : {}),
        ...(tint !== undefined ? { tint } : {}),
      };
  return resolveSpreadsheetMlColor(color, theme, [], {
    add(_code, message) {
      warnings.add(
        "custom-colors",
        message.replace(/cell colors?/g, (value) => (
          value.endsWith("s") ? "worksheet tab colors" : "worksheet tab color"
        )),
        sheetName,
      );
    },
  });
}

function* parseWorksheetPart(
  bytes: Uint8Array,
  name: string,
  visibility: XlsxCoreSheetVisibility,
  sharedStrings: readonly SharedStringEntry[],
  styleCount: number,
  dynamicArrayMetadataIndexes: ReadonlySet<number>,
  theme: SpreadsheetMlTheme | undefined,
  warnings: WarningBag,
): Generator<void, ParsedWorksheetPart, unknown> {
  const cells: XlsxCoreCellRecord[] = [];
  const merges: XlsxCoreMergeRecord[] = [];
  const columns: XlsxCoreColumnDimensionRecord[] = [];
  const rows: XlsxCoreRowDimensionRecord[] = [];
  const tableRelationshipIds: string[] = [];
  const seenTableRelationshipIds = new Set<string>();
  const seenCells = new Set<string>();
  const seenRows = new Set<number>();
  const stack: ElementFrame[] = [];
  let rootSeen = false;
  let sheetDataSeen = false;
  let sheetFormatPrSeen = false;
  let showGridlines = true;
  let showZeros = true;
  let selectedSheetView: {zoomScale?: string; zoomScaleNormal?: string; view?: string} | undefined;
  let primarySheetViewSeen = false;
  let readingSelectedSheetView = false;
  let defaultRowHeight: number | undefined;
  let customHeight: boolean | undefined;
  let zeroHeight: boolean | undefined;
  let tabColor: string | undefined;
  let tabColorSeen = false;
  let frozenRows = 0;
  let frozenColumns = 0;
  let autoFilter: MutableAutoFilter | undefined;
  let tablePartsCount: number | undefined;
  let tablePartsSeen = false;
  let drawingRelationshipId: string | undefined;
  let legacyDrawingRelationshipId: string | undefined;
  let nextRow = 0;
  let currentRow = -1;
  let nextColumn = 0;
  let currentCell: MutableCell | null = null;
  let capture: "formula" | "value" | "inline" | null = null;
  let capturedText = "";

  let work = 0;
  for (const token of tokenizeXml(bytes)) {
    if (++work % 4096 === 0) yield;
    if (token.type === "text" || token.type === "cdata") {
      if (currentCell && capture) capturedText += token.value;
      continue;
    }
    if (token.type === "end-element") {
      const ended = stack.pop();
      finishAutoFilterElement(ended, autoFilter);
      if (
        isSpreadsheetParent(ended, "f")
        || isSpreadsheetParent(ended, "v")
        || isSpreadsheetParent(ended, "t")
      ) {
        const value = readXstringText(ended, capturedText);
        if (currentCell && capture === "formula") currentCell.formulaText += value;
        if (currentCell && capture === "value") currentCell.valueText += value;
        if (currentCell && capture === "inline") currentCell.inlineText += value;
        capturedText = "";
        capture = null;
      }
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
    } else if (autoFilter && parseAutoFilterChild(token, parent, autoFilter, warnings, name)) {
      // Includes markup-compatibility elements inside filter columns.
    } else if (isSpreadsheetMlNamespace(token.name.namespaceUri)) {
      if (token.name.localName === "sheetData" && isSpreadsheetParent(parent, "worksheet")) {
        if (sheetDataSeen) invalidFile("A worksheet contains more than one sheetData element.");
        sheetDataSeen = true;
      } else if (token.name.localName === "sheetFormatPr" && isSpreadsheetParent(parent, "worksheet")) {
        if (sheetFormatPrSeen) invalidFile("A worksheet contains more than one sheetFormatPr element.");
        sheetFormatPrSeen = true;
        defaultRowHeight = parseNonNegativeNumber(attribute(token, "defaultRowHeight"), "A default row height");
        if (attribute(token, "customHeight") !== undefined) customHeight = parseBoolean(attribute(token, "customHeight"), false);
        if (attribute(token, "zeroHeight") !== undefined) zeroHeight = parseBoolean(attribute(token, "zeroHeight"), false);
      } else if (token.name.localName === "tabColor" && isSpreadsheetParent(parent, "sheetPr")) {
        if (tabColorSeen) invalidFile("A worksheet contains more than one tab color.");
        tabColorSeen = true;
        tabColor = parseWorksheetTabColor(token, theme, warnings, name);
      } else if (token.name.localName === "sheetView" && isSpreadsheetParent(parent, "sheetViews")) {
        const primary = Number(attribute(token, "workbookViewId")) === 0;
        readingSelectedSheetView = !selectedSheetView || primary && !primarySheetViewSeen;
        if (readingSelectedSheetView) {
          selectedSheetView = {
            ...(attribute(token, "zoomScale") === undefined ? {} : {zoomScale: attribute(token, "zoomScale")}),
            ...(attribute(token, "zoomScaleNormal") === undefined ? {} : {zoomScaleNormal: attribute(token, "zoomScaleNormal")}),
            ...(attribute(token, "view") === undefined ? {} : {view: attribute(token, "view")}),
          };
          primarySheetViewSeen = primary;
          showGridlines = parseBoolean(attribute(token, "showGridLines"), true);
          showZeros = parseBoolean(attribute(token, "showZeros"), true);
          frozenRows = 0;
          frozenColumns = 0;
        }
      } else if (token.name.localName === "pane" && isSpreadsheetParent(parent, "sheetView") && readingSelectedSheetView) {
        const state = attribute(token, "state");
        if (state === "frozen" || state === "frozenSplit") {
          frozenColumns = parsePaneSplit(
            attribute(token, "xSplit"),
            "The frozen-column count",
            MAX_XLSX_COLUMNS - 1,
          );
          frozenRows = parsePaneSplit(
            attribute(token, "ySplit"),
            "The frozen-row count",
            MAX_XLSX_ROWS - 1,
          );
        } else if (state === "split") {
          warnings.add("unsupported-content", "Split panes are not imported.", name);
        }
      } else if (
        token.name.localName === "autoFilter"
        && isSpreadsheetParent(parent, "worksheet")
      ) {
        if (autoFilter) invalidFile("A worksheet contains more than one autoFilter element.");
        const reference = attribute(token, "ref");
        if (!reference) invalidFile("A worksheet autoFilter is missing its range.");
        autoFilter = {
          range: parseCellOrRangeReference(reference),
          columns: [],
        };
      } else if (
        token.name.localName === "tableParts"
        && isSpreadsheetParent(parent, "worksheet")
      ) {
        if (tablePartsSeen) invalidFile("A worksheet contains more than one tableParts element.");
        tablePartsSeen = true;
        tablePartsCount = parseUnsignedInteger(attribute(token, "count"), "The tableParts count");
      } else if (
        token.name.localName === "tablePart"
        && isSpreadsheetParent(parent, "tableParts")
      ) {
        const relationshipId = token.attributes.find((candidate) => (
          candidate.name.localName === "id"
          && isDocumentRelationshipsNamespace(candidate.name.namespaceUri)
        ))?.value;
        if (!relationshipId) invalidFile("A worksheet tablePart is missing its relationship id.");
        if (seenTableRelationshipIds.has(relationshipId)) {
          invalidFile("A worksheet contains a duplicate tablePart relationship id.");
        }
        seenTableRelationshipIds.add(relationshipId);
        tableRelationshipIds.push(relationshipId);
      } else if (
        token.name.localName === "drawing"
        && isSpreadsheetParent(parent, "worksheet")
      ) {
        if (drawingRelationshipId) {
          invalidFile("A worksheet contains more than one drawing reference.");
        }
        drawingRelationshipId = token.attributes.find((candidate) => (
          candidate.name.localName === "id"
          && isDocumentRelationshipsNamespace(candidate.name.namespaceUri)
        ))?.value;
        if (!drawingRelationshipId) {
          invalidFile("A worksheet drawing is missing its relationship id.");
        }
      } else if (
        token.name.localName === "legacyDrawing"
        && isSpreadsheetParent(parent, "worksheet")
      ) {
        if (legacyDrawingRelationshipId) {
          invalidFile("A worksheet contains more than one legacy drawing reference.");
        }
        legacyDrawingRelationshipId = token.attributes.find((candidate) => (
          candidate.name.localName === "id"
          && isDocumentRelationshipsNamespace(candidate.name.namespaceUri)
        ))?.value;
        if (!legacyDrawingRelationshipId) {
          invalidFile("A worksheet legacy drawing is missing its relationship id.");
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
        const outlineLevel = parseUnsignedInteger(
          attribute(token, "outlineLevel"),
          "A row outline level",
          { maximum: 7 },
        );
        const collapsed = parseBoolean(attribute(token, "collapsed"), false);
        const styleIndex = parseBoolean(attribute(token, "customFormat"), false)
          ? parseUnsignedInteger(attribute(token, "s"), "The row style index", {maximum: styleCount - 1}) : undefined;
        if (height !== undefined || hidden || (outlineLevel ?? 0) > 0 || collapsed || styleIndex !== undefined) {
          rows.push({
            index: currentRow,
            ...(styleIndex !== undefined ? {styleIndex} : {}),
            ...(height !== undefined ? { height } : {}),
            ...(hidden ? { hidden: true } : {}),
            ...((outlineLevel ?? 0) > 0 ? { outlineLevel } : {}),
            ...(collapsed ? { collapsed: true } : {}),
          });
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
        const outlineLevel = parseUnsignedInteger(
          attribute(token, "outlineLevel"),
          "A column outline level",
          { maximum: 7 },
        );
        const collapsed = parseBoolean(attribute(token, "collapsed"), false);
        const styleIndex = parseUnsignedInteger(attribute(token, "style"), "The column style index", {maximum: styleCount - 1});
        if (width !== undefined || hidden || (outlineLevel ?? 0) > 0 || collapsed || styleIndex !== undefined) {
          columns.push({
            min: min - 1,
            max: max - 1,
            ...(styleIndex !== undefined ? {styleIndex} : {}),
            ...(width !== undefined ? { width } : {}),
            ...(hidden ? { hidden: true } : {}),
            ...((outlineLevel ?? 0) > 0 ? { outlineLevel } : {}),
            ...(collapsed ? { collapsed: true } : {}),
          });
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
  if (tablePartsSeen && tableRelationshipIds.length === 0) {
    invalidFile("A worksheet tableParts collection must contain at least one tablePart.");
  }
  if (tablePartsCount !== undefined && tablePartsCount !== tableRelationshipIds.length) {
    invalidFile("A worksheet tableParts count does not match its tablePart children.");
  }
  cells.sort((left, right) => left.row - right.row || left.col - right.col);
  const resolvedCells = resolveFormulaFamilies(cells);
  return {
    worksheet: {
      name,
      visibility,
      ...(tabColor ? { tabColor } : {}),
      showGridlines,
      showZeros,
      ...selectedSheetView,
      ...(defaultRowHeight !== undefined ? {defaultRowHeight} : {}),
      ...(customHeight !== undefined ? {customHeight} : {}),
      ...(zeroHeight !== undefined ? {zeroHeight} : {}),
      frozenRows,
      frozenColumns,
      columns,
      rows,
      cells: resolvedCells,
      merges,
      ...(autoFilter ? { autoFilter: finalizeAutoFilter(autoFilter) } : {}),
    },
    tableRelationshipIds,
    ...(drawingRelationshipId ? { drawingRelationshipId } : {}),
    ...(legacyDrawingRelationshipId ? { legacyDrawingRelationshipId } : {}),
  };
}

const TABLE_TOTAL_FUNCTIONS = new Set<XlsxCoreTableTotalFunction>([
  "none",
  "sum",
  "average",
  "count",
  "countNums",
  "min",
  "max",
  "stdDev",
  "var",
  "custom",
]);

function parseTablePart(
  bytes: Uint8Array,
  sheetName: string,
  warnings: WarningBag,
): XlsxCoreTableRecord {
  const stack: ElementFrame[] = [];
  const columns: XlsxCoreTableColumnRecord[] = [];
  const seenColumnIds = new Set<number>();
  const seenColumnNames = new Set<string>();
  let rootSeen = false;
  let tableId: number | undefined;
  let tableName = "";
  let tableRange: XlsxCoreMergeRecord | undefined;
  let hasHeaders = true;
  let showTotals = false;
  let showFilterButtons = false;
  let tableColumnsSeen = false;
  let tableColumnsCount: number | undefined;
  let autoFilterSeen = false;
  let autoFilter: MutableAutoFilter | undefined;
  let tableStyleSeen = false;
  let currentColumn: MutableTableColumn | null = null;
  let capture: "calculated" | "total" | null = null;
  let style: XlsxCoreTableRecord["style"] = {
    firstColumn: false,
    lastColumn: false,
    bandedRows: false,
    bandedColumns: false,
  };

  for (const token of tokenizeXml(bytes)) {
    if (token.type === "text" || token.type === "cdata") {
      if (currentColumn && capture === "calculated") currentColumn.calculatedFormula += token.value;
      if (currentColumn && capture === "total") currentColumn.totalFormula += token.value;
      continue;
    }
    if (token.type === "end-element") {
      const ended = stack.pop();
      finishAutoFilterElement(ended, autoFilter);
      if (
        isSpreadsheetParent(ended, "calculatedColumnFormula")
        || isSpreadsheetParent(ended, "totalsRowFormula")
      ) {
        if (currentColumn && capture === "calculated") currentColumn.calculatedFormula = readXstringText(ended, currentColumn.calculatedFormula);
        if (currentColumn && capture === "total") currentColumn.totalFormula = readXstringText(ended, currentColumn.totalFormula);
        capture = null;
      }
      if (isSpreadsheetParent(ended, "tableColumn") && currentColumn) {
        const calculatedFormula = currentColumn.calculatedFormula.trim();
        const totalFormula = currentColumn.totalFormula.trim();
        if (
          calculatedFormula.length > MAX_XLSX_DEFINED_NAME_EXPRESSION_LENGTH
          || totalFormula.length > MAX_XLSX_DEFINED_NAME_EXPRESSION_LENGTH
        ) invalidFile("A table formula exceeds the supported XLSX formula length.");
        if (currentColumn.totalFunction === "custom" && !totalFormula) {
          warnings.add(
            "tables-and-filters",
            "A custom table total without formula metadata remains as its materialized cell formula.",
            sheetName,
          );
        } else if (totalFormula && currentColumn.totalFunction !== "custom") {
          warnings.add(
            "tables-and-filters",
            "A table totals formula was normalized to a custom total.",
            sheetName,
          );
          currentColumn.totalFunction = "custom";
        }
        columns.push({
          id: currentColumn.id,
          name: currentColumn.name,
          ...(calculatedFormula
            ? { calculatedFormula: normalizeSpreadsheetFormula(calculatedFormula) }
            : {}),
          ...(currentColumn.totalFunction !== undefined
            ? { totalFunction: currentColumn.totalFunction }
            : {}),
          ...(totalFormula ? { totalFormula: normalizeSpreadsheetFormula(totalFormula) } : {}),
        });
        currentColumn = null;
      }
      continue;
    }
    if (token.type !== "start-element") continue;

    const parent = stack[stack.length - 1];
    if (stack.length === 0) {
      if (
        rootSeen
        || token.name.localName !== "table"
        || !isSpreadsheetMlNamespace(token.name.namespaceUri)
      ) invalidFile("A SpreadsheetML table part has an invalid root element.");
      rootSeen = true;
      tableId = parseUnsignedInteger(attribute(token, "id"), "The table id", {
        minimum: 1,
        maximum: MAX_UNSIGNED_INT,
      });
      const programmaticName = attribute(token, "name");
      const displayName = attribute(token, "displayName");
      if (!programmaticName || !displayName || programmaticName.length > 255 || displayName.length > 255) {
        invalidFile("A SpreadsheetML table has an invalid name.");
      }
      if (programmaticName !== displayName) {
        warnings.add(
          "tables-and-filters",
          "A table's programmatic name was normalized to its display name.",
          sheetName,
        );
      }
      tableName = displayName;
      const reference = attribute(token, "ref");
      if (!reference) invalidFile(`Table ${JSON.stringify(tableName)} is missing its range.`);
      tableRange = parseCellOrRangeReference(reference);
      const headerRowCount = parseUnsignedInteger(
        attribute(token, "headerRowCount"),
        "The table header-row count",
      ) ?? 1;
      const totalsRowCount = parseUnsignedInteger(
        attribute(token, "totalsRowCount"),
        "The table totals-row count",
      ) ?? 0;
      if (headerRowCount > 1 || totalsRowCount > 1) {
        invalidFile("The XLSX codec supports at most one table header and totals row.");
      }
      hasHeaders = headerRowCount === 1;
      showTotals = totalsRowCount === 1;
      if (attribute(token, "tableType") && attribute(token, "tableType") !== "worksheet") {
        warnings.add(
          "tables-and-filters",
          "External and XML-backed table metadata is imported as a worksheet table.",
          sheetName,
        );
      }
    } else if (autoFilter && parseAutoFilterChild(token, parent, autoFilter, warnings, sheetName, true)) {
      // Includes markup-compatibility elements inside filter columns.
    } else if (isSpreadsheetMlNamespace(token.name.namespaceUri)) {
      if (token.name.localName === "autoFilter" && isSpreadsheetParent(parent, "table")) {
        if (autoFilterSeen) invalidFile(`Table ${JSON.stringify(tableName)} has duplicate autoFilter elements.`);
        autoFilterSeen = true;
        showFilterButtons = true;
        const reference = attribute(token, "ref");
        if (!reference) invalidFile(`Table ${JSON.stringify(tableName)} has an autoFilter without a range.`);
        const filterRange = parseCellOrRangeReference(reference);
        autoFilter = { range: filterRange, columns: [] };
        if (
          tableRange
          && (
            filterRange.start.row !== tableRange.start.row
            || filterRange.start.col !== tableRange.start.col
            || filterRange.end.col !== tableRange.end.col
            || filterRange.end.row !== tableRange.end.row - (showTotals ? 1 : 0)
          )
        ) {
          warnings.add(
            "tables-and-filters",
            "A table filter range that differs from its table bounds was normalized.",
            sheetName,
          );
        }
      } else if (token.name.localName === "tableColumns" && isSpreadsheetParent(parent, "table")) {
        if (tableColumnsSeen) invalidFile(`Table ${JSON.stringify(tableName)} has duplicate tableColumns elements.`);
        tableColumnsSeen = true;
        tableColumnsCount = parseUnsignedInteger(
          attribute(token, "count"),
          "The table-column count",
          { minimum: 1, maximum: MAX_XLSX_COLUMNS },
        );
      } else if (
        token.name.localName === "tableColumn"
        && isSpreadsheetParent(parent, "tableColumns")
      ) {
        if (currentColumn) invalidFile("A table column cannot contain another table column.");
        const id = parseUnsignedInteger(attribute(token, "id"), "The table-column id", {
          minimum: 1,
          maximum: MAX_UNSIGNED_INT,
        });
        const columnName = attribute(token, "name");
        if (id === undefined || !columnName) invalidFile("A table column is missing its id or name.");
        const normalizedColumnName = columnName.normalize("NFC").toLowerCase();
        if (seenColumnIds.has(id) || seenColumnNames.has(normalizedColumnName)) {
          invalidFile(`Table ${JSON.stringify(tableName)} contains duplicate column metadata.`);
        }
        seenColumnIds.add(id);
        seenColumnNames.add(normalizedColumnName);
        const totalFunctionText = attribute(token, "totalsRowFunction");
        if (totalFunctionText && !TABLE_TOTAL_FUNCTIONS.has(totalFunctionText as XlsxCoreTableTotalFunction)) {
          invalidFile(`Table ${JSON.stringify(tableName)} has an invalid total function.`);
        }
        currentColumn = {
          id,
          name: columnName,
          ...(totalFunctionText
            ? { totalFunction: totalFunctionText as XlsxCoreTableTotalFunction }
            : {}),
          calculatedFormula: "",
          totalFormula: "",
          calculatedFormulaSeen: false,
          totalFormulaSeen: false,
        };
      } else if (
        currentColumn
        && token.name.localName === "calculatedColumnFormula"
        && isSpreadsheetParent(parent, "tableColumn")
      ) {
        if (currentColumn.calculatedFormulaSeen) invalidFile("A table column has duplicate calculated formulas.");
        currentColumn.calculatedFormulaSeen = true;
        capture = "calculated";
      } else if (
        currentColumn
        && token.name.localName === "totalsRowFormula"
        && isSpreadsheetParent(parent, "tableColumn")
      ) {
        if (currentColumn.totalFormulaSeen) invalidFile("A table column has duplicate totals formulas.");
        currentColumn.totalFormulaSeen = true;
        capture = "total";
      } else if (token.name.localName === "tableStyleInfo" && isSpreadsheetParent(parent, "table")) {
        if (tableStyleSeen) invalidFile(`Table ${JSON.stringify(tableName)} has duplicate tableStyleInfo elements.`);
        tableStyleSeen = true;
        const styleName = attribute(token, "name");
        style = {
          ...(styleName ? { name: styleName } : {}),
          firstColumn: parseBoolean(attribute(token, "showFirstColumn"), false),
          lastColumn: parseBoolean(attribute(token, "showLastColumn"), false),
          bandedRows: parseBoolean(attribute(token, "showRowStripes"), false),
          bandedColumns: parseBoolean(attribute(token, "showColumnStripes"), false),
        };

      }
    }
    stack.push({ localName: token.name.localName, namespaceUri: token.name.namespaceUri });
  }

  if (!rootSeen || tableId === undefined || !tableRange || !tableColumnsSeen) {
    invalidFile("A SpreadsheetML table part is incomplete.");
  }
  if (tableColumnsCount === undefined) {
    invalidFile(`Table ${JSON.stringify(tableName)} is missing its tableColumns count.`);
  }
  if (tableColumnsCount !== undefined && tableColumnsCount !== columns.length) {
    invalidFile(`Table ${JSON.stringify(tableName)} has a mismatched tableColumns count.`);
  }
  const width = tableRange.end.col - tableRange.start.col + 1;
  if (columns.length !== width) {
    invalidFile(`Table ${JSON.stringify(tableName)} column metadata does not match its range.`);
  }
  if (tableRange.end.row - tableRange.start.row + 1 < Number(hasHeaders) + Number(showTotals)) {
    invalidFile(`Table ${JSON.stringify(tableName)} does not contain its header and totals rows.`);
  }
  if (autoFilter?.hiddenButtonColumns?.size) {
    if (autoFilter.hiddenButtonColumns.size === width) showFilterButtons = false;
    else warnings.add("tables-and-filters", "Per-column filter-button visibility was normalized.", sheetName);
  }
  return {
    id: tableId,
    name: tableName,
    range: tableRange,
    hasHeaders,
    showTotals,
    showFilterButtons: hasHeaders && showFilterButtons,
    ...(autoFilter ? { autoFilter: finalizeAutoFilter(autoFilter) } : {}),
    columns,
    style,
  };
}

function relationshipKind(type: string): string {
  return type.slice(type.lastIndexOf("/") + 1);
}

function supportedImageContentType(value: string | undefined): XlsxCoreImageContentType | null {
  return value === "image/png" || value === "image/jpeg" || value === "image/gif"
    ? value
    : null;
}

function imageBytesMatchContentType(
  bytes: Uint8Array,
  contentType: XlsxCoreImageContentType,
): boolean {
  if (contentType === "image/png") {
    const signature = [0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a];
    return signature.every((value, index) => bytes[index] === value);
  }
  if (contentType === "image/jpeg") {
    return bytes[0] === 0xff && bytes[1] === 0xd8 && bytes[2] === 0xff;
  }
  if (bytes.length < 6) return false;
  const signature = String.fromCharCode(...bytes.slice(0, 6));
  return signature === "GIF87a" || signature === "GIF89a";
}

function addWorkbookRelationshipWarnings(
  relationshipTypes: readonly string[],
  warnings: WarningBag,
): void {
  for (const type of relationshipTypes) {
    const kind = relationshipKind(type);
    if (kind === "externalLink" || kind === "connections") {
      warnings.add("external-links", "External workbook links are not imported by the XLSX codec yet.");
    } else if (kind === "vbaProject") {
      warnings.add("macros", "Macros are not imported by the XLSX codec.");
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
    if (kind === "legacyDrawing") {
      warnings.add("notes", "An unsupported legacy comment relationship was not imported.", sheetName);
    } else if (kind === "image") {
      warnings.add("sheet-objects", "A worksheet background image was not imported.", sheetName);
    } else if (kind === "printerSettings") {
      warnings.add("print-settings", "Printer settings are not imported by the XLSX codec yet.", sheetName);
    }
  }
}

export function* planDecodeXlsxCoreWorkbook(pkg: OoxmlPackage): Generator<void, DecodedXlsxCoreWorkbook, unknown> {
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
  const personRelationships = workbookRelationships.relationships.filter(
    (relationship) => relationshipKind(relationship.type) === "person",
  );
  if (personRelationships.length > 1) {
    invalidFile("The workbook contains more than one comment-person relationship.");
  }
  let commentPersons: XlsxCoreCommentPersonRecord[] = [];
  const personRelationship = personRelationships[0];
  if (personRelationship) {
    if (
      personRelationship.targetMode !== "internal"
      || !personRelationship.resolvedTarget
      || personRelationship.resolvedTarget.fragment !== null
    ) invalidFile("The workbook comment-person relationship has an invalid target.");
    const bytes = pkg.parts.get(personRelationship.resolvedTarget.partName);
    if (!bytes) invalidFile("The workbook comment-person part is missing.");
    commentPersons = parseSpreadsheetMlCommentPersons(bytes, warnings);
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
  let differentialStyles: XlsxCoreConcreteStyleRecord[] = [];
  const styleMetadata: {defaultFontColor?: ColorSpec; automaticFontStyleIndexes?: number[]} = {};
  let customTableStyles: XlsxCoreCustomTableStyleRecord[] = [];
  let customColors: string[] = [];
  let numberFormats = parseSpreadsheetMlNumberFormats();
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
    styles = parseSpreadsheetMlStyles(bytes, warnings, theme, styleMetadata);
    numberFormats = parseSpreadsheetMlNumberFormats(bytes);
    differentialStyles = parseSpreadsheetMlDifferentialStyles(bytes, warnings, theme);
    customColors = parseSpreadsheetMlCustomColors(bytes, warnings, theme);
    customTableStyles = parseSpreadsheetMlCustomTableStyles(bytes, differentialStyles.length);
  }
  let sharedStrings: SharedStringEntry[] = [];
  const sharedStringsTarget = sharedStringRelationships[0]?.resolvedTarget;
  if (sharedStringsTarget) {
    if (sharedStringsTarget.fragment !== null) invalidFile("The shared-strings relationship contains a fragment.");
    const bytes = pkg.parts.get(sharedStringsTarget.partName);
    if (!bytes) invalidFile("The shared-strings part is missing.");
    sharedStrings = parseSharedStrings(bytes);
  }

  const pivotCaches: ParsedSpreadsheetMlPivotCache[] = [];
  const pivotCacheByTarget = new Map<string, ParsedSpreadsheetMlPivotCache>();
  const referencedPivotCacheRelationshipIds = new Set<string>();
  // Resolve usage from PivotTable-owned relationships before parsing caches.
  // Malformed unused cache payloads can be skipped without losing a report.
  const pivotCacheTargets = new Set<string>();
  for (const sheet of parsedWorkbook.sheets) {
    const sheetTarget = relationshipById.get(sheet.relationshipId)?.resolvedTarget?.partName;
    const sheetRelationships = sheetTarget ? graph.relationshipsBySource.get(sheetTarget)?.relationships ?? [] : [];
    for (const pivotRelationship of sheetRelationships) {
      if (relationshipKind(pivotRelationship.type) !== "pivotTable" || !pivotRelationship.resolvedTarget) continue;
      for (const relationship of graph.relationshipsBySource.get(pivotRelationship.resolvedTarget.partName)?.relationships ?? []) {
        if (relationshipKind(relationship.type) === "pivotCacheDefinition" && relationship.resolvedTarget)
          pivotCacheTargets.add(relationship.resolvedTarget.partName);
      }
    }
  }
  for (const descriptor of parsedWorkbook.pivotCaches) {
    const relationship = relationshipById.get(descriptor.relationshipId);
    referencedPivotCacheRelationshipIds.add(descriptor.relationshipId);
    const isReferenced = !!relationship?.resolvedTarget && pivotCacheTargets.has(relationship.resolvedTarget.partName);
    try {
      if (
        !relationship
        || relationshipKind(relationship.type) !== "pivotCacheDefinition"
        || relationship.targetMode !== "internal"
        || !relationship.resolvedTarget
        || relationship.resolvedTarget.fragment !== null
      ) invalidFile(`PivotCache ${descriptor.cacheId} has an invalid relationship.`);
      const target = relationship.resolvedTarget.partName;
      if (pivotCacheByTarget.has(target)) {
        invalidFile("Multiple workbook PivotCaches target the same definition part.");
      }
      const cacheBytes = pkg.parts.get(target);
      if (!cacheBytes) invalidFile(`PivotCache ${descriptor.cacheId} is missing its definition part.`);
      let parsedCache = parseSpreadsheetMlPivotCacheDefinition(
        cacheBytes,
        descriptor.cacheId,
        parsedWorkbook.sheets.map((sheet) => sheet.name),
        warnings,
      );
      const cacheRelationships = graph.relationshipsBySource.get(target)?.relationships ?? [];
      const recordRelationships = cacheRelationships.filter((candidate) => (
        relationshipKind(candidate.type) === "pivotCacheRecords"
      ));
      if (parsedCache.recordsRelationshipId) {
        const recordsRelationship = cacheRelationships.find((candidate) => (
          candidate.id === parsedCache.recordsRelationshipId
        ));
        if (
          !recordsRelationship
          || relationshipKind(recordsRelationship.type) !== "pivotCacheRecords"
          || recordsRelationship.targetMode !== "internal"
          || !recordsRelationship.resolvedTarget
          || recordsRelationship.resolvedTarget.fragment !== null
        ) invalidFile(`PivotCache ${descriptor.cacheId} has an invalid records relationship.`);
        if (
          recordRelationships.length !== 1
          || recordRelationships[0]?.id !== parsedCache.recordsRelationshipId
        ) invalidFile(`PivotCache ${descriptor.cacheId} has an unreferenced records relationship.`);
        const recordsBytes = pkg.parts.get(recordsRelationship.resolvedTarget.partName);
        if (!recordsBytes) invalidFile(`PivotCache ${descriptor.cacheId} is missing its records part.`);
        const records = parseSpreadsheetMlPivotCacheRecords(recordsBytes, parsedCache);
        parsedCache = {...parsedCache, records};
        if (
          parsedCache.declaredRecordCount !== undefined
          && parsedCache.declaredRecordCount !== records.length
        ) invalidFile(`PivotCache ${descriptor.cacheId} has inconsistent record counts.`);
      } else if (recordRelationships.length > 0) {
        invalidFile(`PivotCache ${descriptor.cacheId} has an unreferenced records relationship.`);
      }
      pivotCaches.push(parsedCache);
      pivotCacheByTarget.set(target, parsedCache);
    } catch (error) {
      if (isReferenced) throw error;
      warnings.add("pivot-tables", `Skipped orphan PivotCache ${descriptor.cacheId}; no PivotTable references it.`);
    }
  }
  if (workbookRelationships.relationships.some((candidate) => (
    relationshipKind(candidate.type) === "pivotCacheDefinition"
    && !referencedPivotCacheRelationshipIds.has(candidate.id)
  ))) warnings.add("pivot-tables", "Skipped an orphan PivotCache definition relationship; no workbook cache references it.");

  const sheets: XlsxCoreWorksheetRecord[] = [];
  const usedTargets = new Set<string>();
  const usedTableTargets = new Set<string>();
  const usedCommentTargets = new Set<string>();
  const usedThreadedCommentTargets = new Set<string>();
  const usedThreadedCommentIds = new Set<string>();
  const usedThreadedMentionIds = new Set<string>();
  const usedDrawingTargets = new Set<string>();
  const usedChartTargets = new Set<string>();
  const usedLegacyDrawingTargets = new Set<string>();
  const usedPivotTableTargets = new Set<string>();
  const usedTableIds = new Set<number>();
  const usedTableNames = new Set(
    parsedWorkbook.definedNames.map((definedName) => definedName.name.normalize("NFC").toLowerCase()),
  );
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
    const worksheetRelationships = graph.relationshipsBySource.get(target)?.relationships ?? [];
    addWorksheetRelationshipWarnings(
      worksheetRelationships.map((candidate) => candidate.type),
      warnings,
      descriptor.name,
    );
    yield;
    const parsedWorksheet = yield* parseWorksheetPart(
      bytes,
      descriptor.name,
      descriptor.visibility,
      sharedStrings,
      styles.length,
      dynamicArrayMetadataIndexes,
      theme,
      warnings,
    );
    yield;
    const conditionalFormats = parseSpreadsheetMlConditionalFormats(
      bytes,
      differentialStyles.length,
      warnings,
      descriptor.name,
      theme,
    );
    yield;
    const dataValidations = parseSpreadsheetMlDataValidations(
      bytes,
      warnings,
      descriptor.name,
    );
    const printSettings = parseSpreadsheetMlPrintSettings(
      bytes,
      warnings,
      descriptor.name,
    );
    const protection = parseSpreadsheetMlWorksheetProtection(
      bytes,
      warnings,
      descriptor.name,
    );
    const hyperlinks = parseSpreadsheetMlHyperlinks(
      bytes,
      worksheetRelationships,
      target,
      warnings,
      descriptor.name,
    );
    let charts: Array<NonNullable<XlsxCoreWorksheetRecord["charts"]>[number]> = [];
    let images: Array<NonNullable<XlsxCoreWorksheetRecord["images"]>[number]> = [];
    const drawingRelationshipId = parsedWorksheet.drawingRelationshipId;
    if (drawingRelationshipId) {
      const drawingRelationship = worksheetRelationships.find((candidate) => (
        candidate.id === drawingRelationshipId
      ));
      if (
        !drawingRelationship
        || relationshipKind(drawingRelationship.type) !== "drawing"
        || drawingRelationship.targetMode !== "internal"
        || !drawingRelationship.resolvedTarget
        || drawingRelationship.resolvedTarget.fragment !== null
      ) {
        invalidFile(`Worksheet ${JSON.stringify(descriptor.name)} has an invalid drawing relationship.`);
      }
      const drawingTarget = drawingRelationship.resolvedTarget.partName;
      if (usedDrawingTargets.has(drawingTarget)) {
        invalidFile("Multiple worksheets target the same SpreadsheetML drawing part.");
      }
      usedDrawingTargets.add(drawingTarget);
      const drawingBytes = pkg.parts.get(drawingTarget);
      if (!drawingBytes) {
        invalidFile(`A drawing on worksheet ${JSON.stringify(descriptor.name)} is missing.`);
      }
      const drawingRelationships = graph.relationshipsBySource.get(drawingTarget)?.relationships ?? [];
      const frames = parseSpreadsheetMlDrawing(
        drawingBytes,
        parsedWorksheet.worksheet,
        warnings,
        descriptor.name,
      );
      const referencedChartRelationshipIds = new Set<string>();
      const referencedImageRelationshipIds = new Set<string>();
      for (const frame of frames) {
        if (frame.kind === "chart") {
          if (referencedChartRelationshipIds.has(frame.relationshipId)) {
            invalidFile("A worksheet drawing contains duplicate chart relationship references.");
          }
          referencedChartRelationshipIds.add(frame.relationshipId);
          const chartRelationship = drawingRelationships.find((candidate) => (
            candidate.id === frame.relationshipId
          ));
          if (
            !chartRelationship
            || relationshipKind(chartRelationship.type) !== "chart"
            || chartRelationship.targetMode !== "internal"
            || !chartRelationship.resolvedTarget
            || chartRelationship.resolvedTarget.fragment !== null
          ) {
            invalidFile(`A chart on worksheet ${JSON.stringify(descriptor.name)} has an invalid relationship.`);
          }
          const chartTarget = chartRelationship.resolvedTarget.partName;
          if (usedChartTargets.has(chartTarget)) {
            invalidFile("Multiple drawing frames target the same SpreadsheetML chart part.");
          }
          usedChartTargets.add(chartTarget);
          const chartBytes = pkg.parts.get(chartTarget);
          if (!chartBytes) {
            invalidFile(`A chart on worksheet ${JSON.stringify(descriptor.name)} is missing.`);
          }
          const chart = parseSpreadsheetMlChart(
            chartBytes,
            parsedWorkbook.sheets.map((sheet) => sheet.name),
            frame.name,
            frame.anchor,
            frame.zIndex,
            warnings,
            descriptor.name,
            theme,
          );
          if (chart) charts.push(chart);
          continue;
        }

        referencedImageRelationshipIds.add(frame.relationshipId);
        const imageRelationship = drawingRelationships.find((candidate) => (
          candidate.id === frame.relationshipId
        ));
        if (
          !imageRelationship
          || relationshipKind(imageRelationship.type) !== "image"
          || imageRelationship.targetMode !== "internal"
          || !imageRelationship.resolvedTarget
          || imageRelationship.resolvedTarget.fragment !== null
        ) {
          invalidFile(`An image on worksheet ${JSON.stringify(descriptor.name)} has an invalid relationship.`);
        }
        const imageTarget = imageRelationship.resolvedTarget.partName;
        const imageBytes = pkg.parts.get(imageTarget);
        if (!imageBytes) {
          invalidFile(`An image on worksheet ${JSON.stringify(descriptor.name)} is missing.`);
        }
        const contentType = supportedImageContentType(graph.contentTypeByPart.get(imageTarget));
        if (!contentType) {
          warnings.add(
            "sheet-objects",
            `An embedded worksheet image with unsupported content type ${JSON.stringify(graph.contentTypeByPart.get(imageTarget) ?? "unknown")} was not imported.`,
            descriptor.name,
          );
          continue;
        }
        if (!imageBytesMatchContentType(imageBytes, contentType)) {
          invalidFile(`An image on worksheet ${JSON.stringify(descriptor.name)} does not match its declared content type.`);
        }
        images.push({
          name: frame.name,
          zIndex: frame.zIndex,
          anchor: frame.anchor,
          contentType,
          data: imageBytes.slice(),
          ...(frame.description ? { description: frame.description } : {}),
          ...(frame.title ? { title: frame.title } : {}),
        });
      }
      if (drawingRelationships.some((candidate) => (
        relationshipKind(candidate.type) === "chart"
        && !referencedChartRelationshipIds.has(candidate.id)
      ))) {
        invalidFile(`A drawing on worksheet ${JSON.stringify(descriptor.name)} has an unreferenced chart relationship.`);
      }
      if (drawingRelationships.some((candidate) => (
        relationshipKind(candidate.type) === "image"
        && !referencedImageRelationshipIds.has(candidate.id)
      ))) {
        invalidFile(`A drawing on worksheet ${JSON.stringify(descriptor.name)} has an unreferenced image relationship.`);
      }
    }
    if (worksheetRelationships.some((candidate) => (
      relationshipKind(candidate.type) === "drawing"
      && candidate.id !== drawingRelationshipId
    ))) {
      invalidFile(`Worksheet ${JSON.stringify(descriptor.name)} has an unreferenced drawing relationship.`);
    }
    const commentRelationships = worksheetRelationships.filter((candidate) => (
      relationshipKind(candidate.type) === "comments"
    ));
    if (commentRelationships.length > 1) {
      invalidFile(`Worksheet ${JSON.stringify(descriptor.name)} has multiple comments relationships.`);
    }
    let notes: ReturnType<typeof parseSpreadsheetMlComments> = [];
    const commentRelationship = commentRelationships[0];
    if (commentRelationship) {
      if (
        commentRelationship.targetMode !== "internal"
        || !commentRelationship.resolvedTarget
        || commentRelationship.resolvedTarget.fragment !== null
      ) {
        invalidFile(`Worksheet ${JSON.stringify(descriptor.name)} has an invalid comments relationship.`);
      }
      const commentTarget = commentRelationship.resolvedTarget.partName;
      if (usedCommentTargets.has(commentTarget)) {
        invalidFile("Multiple worksheets target the same SpreadsheetML comments part.");
      }
      usedCommentTargets.add(commentTarget);
      const commentBytes = pkg.parts.get(commentTarget);
      if (!commentBytes) {
        invalidFile(`A comments part on worksheet ${JSON.stringify(descriptor.name)} is missing.`);
      }
      notes = parseSpreadsheetMlComments(commentBytes, warnings, descriptor.name);
    }
    const threadedCommentRelationships = worksheetRelationships.filter((candidate) => (
      relationshipKind(candidate.type) === "threadedComment"
    ));
    if (threadedCommentRelationships.length > 1) {
      invalidFile(`Worksheet ${JSON.stringify(descriptor.name)} has multiple threaded-comment relationships.`);
    }
    let threadedComments: ReturnType<typeof parseSpreadsheetMlThreadedComments> = [];
    const threadedCommentRelationship = threadedCommentRelationships[0];
    if (threadedCommentRelationship) {
      if (!personRelationship) {
        invalidFile("A worksheet has threaded comments but the workbook has no comment-person part.");
      }
      if (
        threadedCommentRelationship.targetMode !== "internal"
        || !threadedCommentRelationship.resolvedTarget
        || threadedCommentRelationship.resolvedTarget.fragment !== null
      ) {
        invalidFile(`Worksheet ${JSON.stringify(descriptor.name)} has an invalid threaded-comment relationship.`);
      }
      const threadedCommentTarget = threadedCommentRelationship.resolvedTarget.partName;
      if (usedThreadedCommentTargets.has(threadedCommentTarget)) {
        invalidFile("Multiple worksheets target the same threaded-comments part.");
      }
      usedThreadedCommentTargets.add(threadedCommentTarget);
      const threadedCommentBytes = pkg.parts.get(threadedCommentTarget);
      if (!threadedCommentBytes) {
        invalidFile(`A threaded-comments part on worksheet ${JSON.stringify(descriptor.name)} is missing.`);
      }
      threadedComments = parseSpreadsheetMlThreadedComments(
        threadedCommentBytes,
        commentPersons,
        warnings,
        descriptor.name,
      );
      for (const comment of threadedComments) {
        if (usedThreadedCommentIds.has(comment.id)) {
          invalidFile("Threaded-comment IDs must be unique across the workbook.");
        }
        usedThreadedCommentIds.add(comment.id);
        for (const mention of comment.mentions ?? []) {
          if (usedThreadedMentionIds.has(mention.id)) {
            invalidFile("Threaded-comment mention IDs must be unique across the workbook.");
          }
          usedThreadedMentionIds.add(mention.id);
        }
      }
    }
    const legacyDrawingRelationshipId = parsedWorksheet.legacyDrawingRelationshipId;
    if (legacyDrawingRelationshipId) {
      const legacyDrawingRelationship = worksheetRelationships.find((candidate) => (
        candidate.id === legacyDrawingRelationshipId
      ));
      if (
        !legacyDrawingRelationship
        || relationshipKind(legacyDrawingRelationship.type) !== "vmlDrawing"
        || legacyDrawingRelationship.targetMode !== "internal"
        || !legacyDrawingRelationship.resolvedTarget
        || legacyDrawingRelationship.resolvedTarget.fragment !== null
      ) {
        invalidFile(`Worksheet ${JSON.stringify(descriptor.name)} has an invalid legacy drawing relationship.`);
      }
      const legacyDrawingTarget = legacyDrawingRelationship.resolvedTarget.partName;
      if (usedLegacyDrawingTargets.has(legacyDrawingTarget)) {
        invalidFile("Multiple worksheets target the same legacy VML drawing part.");
      }
      usedLegacyDrawingTargets.add(legacyDrawingTarget);
      const legacyDrawingBytes = pkg.parts.get(legacyDrawingTarget);
      if (!legacyDrawingBytes) {
        invalidFile(`A legacy drawing on worksheet ${JSON.stringify(descriptor.name)} is missing.`);
      }
      inspectLegacyNoteVml(legacyDrawingBytes, notes, warnings, descriptor.name);
    } else if (notes.length > 0) {
      warnings.add(
        "notes",
        "Cell notes were imported without their legacy VML presentation shapes.",
        descriptor.name,
      );
    }
    const tables = parsedWorksheet.tableRelationshipIds.map((relationshipId) => {
      const tableRelationship = worksheetRelationships.find((candidate) => candidate.id === relationshipId);
      if (
        !tableRelationship
        || relationshipKind(tableRelationship.type) !== "table"
        || !tableRelationship.resolvedTarget
        || tableRelationship.resolvedTarget.fragment !== null
      ) {
        invalidFile(`Worksheet ${JSON.stringify(descriptor.name)} has an invalid table relationship.`);
      }
      const tableTarget = tableRelationship.resolvedTarget.partName;
      if (usedTableTargets.has(tableTarget)) {
        invalidFile("Multiple tablePart entries target the same SpreadsheetML table part.");
      }
      usedTableTargets.add(tableTarget);
      const tableBytes = pkg.parts.get(tableTarget);
      if (!tableBytes) invalidFile(`A table on worksheet ${JSON.stringify(descriptor.name)} is missing its part.`);
      const table = parseTablePart(tableBytes, descriptor.name, warnings);
      const normalizedName = table.name.normalize("NFC").toLowerCase();
      if (usedTableIds.has(table.id) || usedTableNames.has(normalizedName)) {
        invalidFile("SpreadsheetML table ids and names must be unique across the workbook.");
      }
      usedTableIds.add(table.id);
      usedTableNames.add(normalizedName);
      return table;
    });
    const referencedTableRelationshipIds = new Set(parsedWorksheet.tableRelationshipIds);
    if (worksheetRelationships.some((candidate) => (
      relationshipKind(candidate.type) === "table"
      && !referencedTableRelationshipIds.has(candidate.id)
    ))) {
      invalidFile(`Worksheet ${JSON.stringify(descriptor.name)} has an unreferenced table relationship.`);
    }
    const pivotTables = worksheetRelationships
      .filter((candidate) => relationshipKind(candidate.type) === "pivotTable")
      .map((pivotRelationship) => {
        if (
          pivotRelationship.targetMode !== "internal"
          || !pivotRelationship.resolvedTarget
          || pivotRelationship.resolvedTarget.fragment !== null
        ) invalidFile(`Worksheet ${JSON.stringify(descriptor.name)} has an invalid PivotTable relationship.`);
        const pivotTarget = pivotRelationship.resolvedTarget.partName;
        if (usedPivotTableTargets.has(pivotTarget)) {
          invalidFile("Multiple worksheets target the same PivotTable definition part.");
        }
        usedPivotTableTargets.add(pivotTarget);
        const pivotBytes = pkg.parts.get(pivotTarget);
        if (!pivotBytes) {
          invalidFile(`A PivotTable on worksheet ${JSON.stringify(descriptor.name)} is missing its definition part.`);
        }
        const pivot = parseSpreadsheetMlPivotTableDefinition(
          pivotBytes,
          numberFormats,
          warnings,
          descriptor.name,
          customTableStyles.map(style => style.name),
        );
        const pivotRelationships = graph.relationshipsBySource.get(pivotTarget)?.relationships ?? [];
        const cacheRelationships = pivotRelationships.filter((candidate) => (
          relationshipKind(candidate.type) === "pivotCacheDefinition"
        ));
        if (cacheRelationships.length !== 1) {
          invalidFile(`PivotTable ${JSON.stringify(pivot.name)} must reference exactly one PivotCache definition.`);
        }
        const cacheRelationship = cacheRelationships[0]!;
        if (
          cacheRelationship.targetMode !== "internal"
          || !cacheRelationship.resolvedTarget
          || cacheRelationship.resolvedTarget.fragment !== null
        ) invalidFile(`PivotTable ${JSON.stringify(pivot.name)} has an invalid PivotCache relationship.`);
        const cache = pivotCacheByTarget.get(cacheRelationship.resolvedTarget.partName);
        if (!cache || cache.cacheId !== pivot.cacheId) {
          invalidFile(`PivotTable ${JSON.stringify(pivot.name)} references a mismatched PivotCache.`);
        }
        return pivot;
      });
    const reservedPivotNames = new Set(pivotTables.map(pivot => pivotNameKey(pivot.name)));
    const occupiedPivotNames = new Set<string>();
    for (const [index, pivot] of pivotTables.entries()) {
      let name = pivot.name;
      if (occupiedPivotNames.has(pivotNameKey(pivot.name))) {
        const original = pivot.name;
        const base = original.trim().replace(/[0-9]+$/, "");
        let ordinal = BigInt(/[0-9]+$/.exec(original.trim())?.[0] ?? 0) + 1n;
        // Excel limits PivotTable names to 255 characters; shorten the base, not the ordinal.
        const candidate = () => `${base.slice(0, Math.max(0, 255 - String(ordinal).length))}${ordinal}`;
        while (reservedPivotNames.has(pivotNameKey(candidate()))) ordinal++;
        name = candidate();
        pivotTables[index] = {...pivot, name};
        reservedPivotNames.add(pivotNameKey(name));
        warnings.add("pivot-tables", `Renamed PivotTable ${JSON.stringify(original)} to ${JSON.stringify(name)} on sheet ${JSON.stringify(descriptor.name)} to keep names unique.`, descriptor.name);
      }
      occupiedPivotNames.add(pivotNameKey(name));
    }
    sheets.push({
      ...parsedWorksheet.worksheet,
      ...(tables.length > 0 ? { tables } : {}),
      ...(conditionalFormats.length > 0 ? { conditionalFormats } : {}),
      ...(dataValidations.length > 0 ? { dataValidations } : {}),
      ...(hyperlinks.length > 0 ? { hyperlinks } : {}),
      ...(notes.length > 0 ? { notes } : {}),
      ...(threadedComments.length > 0 ? { threadedComments } : {}),
      ...(charts.length > 0 ? { charts } : {}),
      ...(images.length > 0 ? { images } : {}),
      ...(pivotTables.length > 0 ? { pivotTables } : {}),
      ...(printSettings ? { printSettings } : {}),
      ...(protection ? { protection } : {}),
    });
  }

  // Attribute diagnostics to a worksheet through its owned parts, including
  // PivotTable -> PivotCache links. Shared parts use the first owning sheet.
  const sheetNameByPart = new Map<string, string>();
  for (const descriptor of parsedWorkbook.sheets) {
    const root = relationshipById.get(descriptor.relationshipId)?.resolvedTarget?.partName;
    const pending = root ? [root] : [];
    while (pending.length > 0) {
      const partName = pending.pop()!;
      if (sheetNameByPart.has(partName)) continue;
      sheetNameByPart.set(partName, descriptor.name);
      for (const relationship of graph.relationshipsBySource.get(partName)?.relationships ?? []) {
        if (relationship.resolvedTarget && relationship.resolvedTarget.fragment === null) {
          pending.push(relationship.resolvedTarget.partName);
        }
      }
    }
  }
  for (const ignored of graph.ignoredRelationships) {
    const partName = relationshipPartNameForSource(ignored.sourcePartName);
    warnings.addPartWarning(partName,
      `Ignored a relationship in ${JSON.stringify(partName)} missing ${ignored.missingAttributes.join(", ")}.`,
      ignored.sourcePartName === null ? undefined : sheetNameByPart.get(ignored.sourcePartName));
  }
  for (const [partName, bytes] of pkg.parts) {
    const count = forbiddenCharacterReplacementCount(bytes);
    if (count === 0) continue;
    const pivotCache = graph.contentTypeByPart.get(partName)?.includes("pivotCache");
    warnings.addPartWarning(partName,
      `Replaced ${count} forbidden XML character(s) in ${JSON.stringify(partName)} with U+FFFD${pivotCache ? "; matching pivot items may be affected" : ""}.`,
      sheetNameByPart.get(partName));
  }

  const withPrintDefinedNames = applySpreadsheetMlPrintDefinedNames(
    parsedWorkbook.definedNames,
    sheets,
    warnings,
  );

  return {
    workbook: {
      dateSystem: parsedWorkbook.dateSystem,
      calculationMode: parsedWorkbook.calculationMode,
      fullCalculationOnLoad: parsedWorkbook.fullCalculationOnLoad,
      ...(customColors.length > 0 ? { customColors } : {}),
      ...(commentPersons.length > 0 ? { commentPersons } : {}),
      styles,
      ...(styleMetadata.defaultFontColor === undefined ? {} : {defaultFontColor: styleMetadata.defaultFontColor}),
      ...(spreadsheetMlColorTheme(theme) ? {colorTheme: spreadsheetMlColorTheme(theme)} : {}),
      ...(customTableStyles.length ? {customTableStyles} : {}),
      ...(differentialStyles.length > 0 ? { differentialStyles } : {}),
      sheets: withPrintDefinedNames.sheets,
      ...(withPrintDefinedNames.definedNames.length > 0
        ? { definedNames: withPrintDefinedNames.definedNames }
        : {}),
      ...(pivotCaches.length > 0
        ? {
            pivotCaches: pivotCaches.map(({
              recordsRelationshipId: _recordsRelationshipId,
              declaredRecordCount: _declaredRecordCount,
              ...cache
            }) => cache),
          }
        : {}),
    },
    ...(styleMetadata.automaticFontStyleIndexes?.length ? {automaticFontStyleIndexes: styleMetadata.automaticFontStyleIndexes} : {}),
    warnings: warnings.values(),
  };
}

export function decodeXlsxCoreWorkbook(pkg: OoxmlPackage): DecodedXlsxCoreWorkbook {
  const plan = planDecodeXlsxCoreWorkbook(pkg);
  let step = plan.next(); while (!step.done) step = plan.next();
  return step.value;
}
