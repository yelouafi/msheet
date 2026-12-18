import {colorSpecKey} from "@msheet/color";
import {dateGroupFields, isFilterDateGroup} from "./filter-date-groups";
import {writeXstringAttribute, xstringUnsupportedFields, writeXstringXml as writeXml} from "./spreadsheetml-xstring";
import {pivotNameKey} from "./spreadsheetml-pivot-tables";
import {writeSpreadsheetMlTheme} from "./spreadsheetml-theme-writer";
import {
  colToLetter,
  isValidXlsxDefinedName as isValidNamedRangeName,
  isValidXlsxTableName as isValidSpreadsheetTableName,
  labelToCoord,
  normalizeXlsxTimestamp,
} from "./spreadsheet-primitives";
import {
  CONTENT_TYPES_PART_NAME,
  RELATIONSHIPS_CONTENT_TYPE,
  createContentTypeRegistry,
  createOoxmlPackage,
  createRelationshipSet,
  readOoxmlPackageGraph,
  relationshipPartNameForSource,
  writeContentTypes,
  writeRelationships,
  type OoxmlPackage,
  type XmlElementNode,
  type XmlWriteAttribute,
  type XmlWriteNode,
} from "@msheet/ooxml";
import type {
  XlsxCoreCellRecord,
  XlsxCoreCellValue,
  XlsxCoreAutoFilterRecord,
  XlsxCoreColumnDimensionRecord,
  XlsxCoreDefinedNameRecord,
  XlsxCoreMergeRecord,
  XlsxCorePivotCacheRecord,
  XlsxCorePivotTableRecord,
  XlsxCoreRowDimensionRecord,
  XlsxCoreTableRecord,
  XlsxCoreTextRun,
  XlsxCoreWorkbookRecord,
  XlsxCoreWorksheetRecord,
} from "./xlsx-core-records";
import { serializeSpreadsheetFormula } from "./spreadsheetml-formulas";
import { colorElement, writeSpreadsheetMlStyles } from "./spreadsheetml-styles";
import { writeSpreadsheetMlConditionalFormats } from "./spreadsheetml-conditional-formats";
import { writeSpreadsheetMlDataValidations } from "./spreadsheetml-data-validations";
import { writeSpreadsheetMlHyperlinks } from "./spreadsheetml-hyperlinks";
import { writeSpreadsheetMlDrawing } from "./spreadsheetml-drawings";
import { writeSpreadsheetMlChart } from "./spreadsheetml-charts";
import {
  writeLegacyNoteVml,
  writeSpreadsheetMlComments,
} from "./spreadsheetml-comments";
import {
  writeSpreadsheetMlCommentPersons,
  writeSpreadsheetMlThreadedComments,
} from "./spreadsheetml-threaded-comments";
import {
  createSpreadsheetMlPrintDefinedNames,
  writeSpreadsheetMlPrintElements,
} from "./spreadsheetml-print-settings";
import { writeSpreadsheetMlWorksheetProtection } from "./spreadsheetml-protection";
import { writeDynamicArrayMetadata } from "./spreadsheetml-metadata";
import {
  writeSpreadsheetMlPivotCacheDefinition,
  writeSpreadsheetMlPivotCacheRecords,
  writeSpreadsheetMlPivotTableDefinition,
} from "./spreadsheetml-pivot-tables-writer";
import { XlsxWorkbookFormatError, type XlsxWarning } from "./xlsx-workbook";
import { validateXlsxCoreWorkbookModel } from "./xlsx-model-validation";

const SPREADSHEETML_NAMESPACE =
  "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const DOCUMENT_RELATIONSHIPS_NAMESPACE =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const OFFICE_DOCUMENT_RELATIONSHIP =
  `${DOCUMENT_RELATIONSHIPS_NAMESPACE}/officeDocument`;
const WORKSHEET_RELATIONSHIP = `${DOCUMENT_RELATIONSHIPS_NAMESPACE}/worksheet`;
const SHARED_STRINGS_RELATIONSHIP = `${DOCUMENT_RELATIONSHIPS_NAMESPACE}/sharedStrings`;
const STYLES_RELATIONSHIP = `${DOCUMENT_RELATIONSHIPS_NAMESPACE}/styles`;
const SHEET_METADATA_RELATIONSHIP = `${DOCUMENT_RELATIONSHIPS_NAMESPACE}/sheetMetadata`;
const TABLE_RELATIONSHIP = `${DOCUMENT_RELATIONSHIPS_NAMESPACE}/table`;
const HYPERLINK_RELATIONSHIP = `${DOCUMENT_RELATIONSHIPS_NAMESPACE}/hyperlink`;
const COMMENTS_RELATIONSHIP = `${DOCUMENT_RELATIONSHIPS_NAMESPACE}/comments`;
const VML_DRAWING_RELATIONSHIP = `${DOCUMENT_RELATIONSHIPS_NAMESPACE}/vmlDrawing`;
const DRAWING_RELATIONSHIP = `${DOCUMENT_RELATIONSHIPS_NAMESPACE}/drawing`;
const CHART_RELATIONSHIP = `${DOCUMENT_RELATIONSHIPS_NAMESPACE}/chart`;
const IMAGE_RELATIONSHIP = `${DOCUMENT_RELATIONSHIPS_NAMESPACE}/image`;
const PIVOT_CACHE_DEFINITION_RELATIONSHIP =
  `${DOCUMENT_RELATIONSHIPS_NAMESPACE}/pivotCacheDefinition`;
const PIVOT_CACHE_RECORDS_RELATIONSHIP =
  `${DOCUMENT_RELATIONSHIPS_NAMESPACE}/pivotCacheRecords`;
const PIVOT_TABLE_RELATIONSHIP = `${DOCUMENT_RELATIONSHIPS_NAMESPACE}/pivotTable`;
const THREADED_COMMENT_RELATIONSHIP =
  "http://schemas.microsoft.com/office/2017/10/relationships/threadedComment";
const COMMENT_PERSON_RELATIONSHIP =
  "http://schemas.microsoft.com/office/2017/10/relationships/person";
const WORKBOOK_CONTENT_TYPE =
  "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml";
const WORKSHEET_CONTENT_TYPE =
  "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml";
const SHARED_STRINGS_CONTENT_TYPE =
  "application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml";
const STYLES_CONTENT_TYPE =
  "application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml";
const SHEET_METADATA_CONTENT_TYPE =
  "application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml";
const TABLE_CONTENT_TYPE =
  "application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml";
const COMMENTS_CONTENT_TYPE =
  "application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml";
const VML_DRAWING_CONTENT_TYPE =
  "application/vnd.openxmlformats-officedocument.vmlDrawing";
const DRAWING_CONTENT_TYPE =
  "application/vnd.openxmlformats-officedocument.drawing+xml";
const CHART_CONTENT_TYPE =
  "application/vnd.openxmlformats-officedocument.drawingml.chart+xml";
const PIVOT_CACHE_DEFINITION_CONTENT_TYPE =
  "application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheDefinition+xml";
const PIVOT_CACHE_RECORDS_CONTENT_TYPE =
  "application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheRecords+xml";
const PIVOT_TABLE_CONTENT_TYPE =
  "application/vnd.openxmlformats-officedocument.spreadsheetml.pivotTable+xml";
const THREADED_COMMENTS_CONTENT_TYPE = "application/vnd.ms-excel.threadedcomments+xml";
const COMMENT_PERSON_CONTENT_TYPE = "application/vnd.ms-excel.person+xml";
const MAX_XLSX_ROWS = 1_048_576;
const MAX_XLSX_COLUMNS = 16_384;
const MAX_XLSX_CELL_TEXT_LENGTH = 32_767;
const MAX_XLSX_FORMULA_LENGTH = 8_192;
const MAX_XLSX_DEFINED_NAME_COMMENT_LENGTH = 255;
const MAX_UNSIGNED_INT = 4_294_967_295;

interface SharedStringTable {
  count: number;
  entries: Extract<XlsxCoreCellValue, {kind: "string"}>[];
  indexByValue: ReadonlyMap<string, number>;
}

interface TablePartAssignment {
  readonly table: XlsxCoreTableRecord;
  readonly partName: string;
  readonly relationshipId: string;
}

interface HyperlinkRelationshipAssignment {
  readonly recordIndex: number;
  readonly relationshipId: string;
  readonly target: string;
}

interface NotePartAssignment {
  readonly commentsPartName: string;
  readonly commentsRelationshipId: string;
  readonly vmlPartName: string;
  readonly vmlRelationshipId: string;
}

interface ThreadedCommentPartAssignment {
  readonly partName: string;
  readonly relationshipId: string;
}

interface ChartPartAssignment {
  readonly chart: NonNullable<XlsxCoreWorksheetRecord["charts"]>[number];
  readonly partName: string;
  readonly relationshipId: string;
  readonly chartIndex: number;
}

interface ImagePartAssignment {
  readonly image: NonNullable<XlsxCoreWorksheetRecord["images"]>[number];
  readonly partName: string;
  readonly relationshipId: string;
}

type DrawingObjectPartAssignment =
  | { readonly kind: "chart"; readonly assignment: ChartPartAssignment }
  | { readonly kind: "image"; readonly assignment: ImagePartAssignment };

interface DrawingPartAssignment {
  readonly partName: string;
  readonly relationshipId: string;
  readonly charts: readonly ChartPartAssignment[];
  readonly images: readonly ImagePartAssignment[];
  readonly objects: readonly DrawingObjectPartAssignment[];
}

interface PivotCachePartAssignment {
  readonly cache: XlsxCorePivotCacheRecord;
  readonly definitionPartName: string;
  readonly recordsPartName: string;
  readonly recordsRelationshipId: string;
  readonly workbookRelationshipId: string;
}

interface PivotTablePartAssignment {
  readonly cache: PivotCachePartAssignment;
  readonly partName: string;
  readonly pivotTable: XlsxCorePivotTableRecord;
  readonly relationshipId: string;
}

function invalidFile(message: string): never {
  throw new XlsxWorkbookFormatError("invalid-file", message);
}

function imageExtension(contentType: "image/png" | "image/jpeg" | "image/gif"): string {
  if (contentType === "image/png") return "png";
  if (contentType === "image/jpeg") return "jpeg";
  return "gif";
}

function validateImageBytes(
  bytes: Uint8Array,
  contentType: "image/png" | "image/jpeg" | "image/gif",
): void {
  let valid = false;
  if (contentType === "image/png") {
    const signature = [0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a];
    valid = signature.every((value, index) => bytes[index] === value);
  } else if (contentType === "image/jpeg") {
    valid = bytes[0] === 0xff && bytes[1] === 0xd8 && bytes[2] === 0xff;
  } else if (bytes.length >= 6) {
    const signature = String.fromCharCode(...bytes.slice(0, 6));
    valid = signature === "GIF87a" || signature === "GIF89a";
  }
  if (!valid) invalidFile("An embedded worksheet image does not match its declared content type.");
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

function relationshipAttribute(localName: string, value: string): XmlWriteAttribute {
  return {
    name: {
      prefix: "r",
      localName,
      namespaceUri: DOCUMENT_RELATIONSHIPS_NAMESPACE,
    },
    value,
  };
}

function textElement(localName: string, value: string): XmlElementNode {
  return element(localName, [], [{ type: "text", value }]);
}

function cellReference(row: number, col: number): string {
  if (
    !Number.isInteger(row)
    || !Number.isInteger(col)
    || row < 0
    || row >= MAX_XLSX_ROWS
    || col < 0
    || col >= MAX_XLSX_COLUMNS
  ) {
    return invalidFile("A cell coordinate is outside the XLSX grid.");
  }
  return `${colToLetter(col)}${row + 1}`;
}

function mergeReference(merge: XlsxCoreMergeRecord): string {
  if (merge.start.row > merge.end.row || merge.start.col > merge.end.col) {
    return invalidFile("A merged-cell range is reversed.");
  }
  return `${cellReference(merge.start.row, merge.start.col)}:${cellReference(merge.end.row, merge.end.col)}`;
}

function parseFormulaReference(reference: string): XlsxCoreMergeRecord {
  const [startText, endText = startText, extra] = reference.split(":");
  const start = startText ? labelToCoord(startText.replace(/\$/g, "")) : null;
  const end = endText ? labelToCoord(endText.replace(/\$/g, "")) : null;
  if (
    extra !== undefined
    || !start
    || !end
    || start.row < 0
    || start.col < 0
    || end.row < start.row
    || end.col < start.col
    || end.row >= MAX_XLSX_ROWS
    || end.col >= MAX_XLSX_COLUMNS
  ) invalidFile(`A formula range is invalid: ${JSON.stringify(reference)}.`);
  return { start, end };
}

function rangeContains(range: XlsxCoreMergeRecord, row: number, col: number): boolean {
  return row >= range.start.row
    && row <= range.end.row
    && col >= range.start.col
    && col <= range.end.col;
}

function rangesOverlap(left: XlsxCoreMergeRecord, right: XlsxCoreMergeRecord): boolean {
  return left.start.row <= right.end.row
    && left.end.row >= right.start.row
    && left.start.col <= right.end.col
    && left.end.col >= right.start.col;
}

function validateFormulaFamilies(sheet: XlsxCoreWorksheetRecord): void {
  const sharedAnchors = new Map<number, XlsxCoreMergeRecord>();
  const sharedCells: XlsxCoreCellRecord[] = [];
  const occupiedArrayCells = new Set<string>();
  for (const cell of sheet.cells) {
    const formula = cell.formula;
    if (!formula) continue;
    if (formula.kind === "data-table") {
      invalidFile("Data-table formulas are import-only in the XLSX codec.");
    }
    if (formula.kind === "ordinary") {
      if (formula.expression === null || formula.expression.length === 0) {
        invalidFile("An ordinary formula is missing its expression.");
      }
      continue;
    }
    if (formula.kind === "shared") {
      if (formula.sharedIndex === undefined) {
        invalidFile("A shared formula is missing its shared group index.");
      }
      sharedCells.push(cell);
      if (formula.expression === null) continue;
      if (formula.expression.length === 0 || !formula.reference) {
        invalidFile("A shared formula anchor is missing its expression or range.");
      }
      const range = parseFormulaReference(formula.reference);
      if (cell.row !== range.start.row || cell.col !== range.start.col) {
        invalidFile("A shared formula anchor is not the top-left cell of its range.");
      }
      if (sharedAnchors.has(formula.sharedIndex)) {
        invalidFile("A worksheet contains duplicate shared formula anchors.");
      }
      sharedAnchors.set(formula.sharedIndex, range);
      continue;
    }
    if (formula.expression === null || formula.expression.length === 0 || !formula.reference) {
      invalidFile("An array formula anchor is missing its expression or range.");
    }
    const range = parseFormulaReference(formula.reference);
    if (cell.row !== range.start.row || cell.col !== range.start.col) {
      invalidFile("An array formula anchor is not the top-left cell of its range.");
    }
    for (let row = range.start.row; row <= range.end.row; row++) {
      for (let col = range.start.col; col <= range.end.col; col++) {
        const key = `${row},${col}`;
        if (occupiedArrayCells.has(key)) invalidFile("Array formula ranges overlap.");
        occupiedArrayCells.add(key);
      }
    }
  }
  for (const cell of sharedCells) {
    const formula = cell.formula!;
    const range = formula.sharedIndex === undefined
      ? undefined
      : sharedAnchors.get(formula.sharedIndex);
    if (!range) invalidFile("A shared formula references a missing anchor.");
    if (!rangeContains(range, cell.row, cell.col)) {
      invalidFile("A shared formula cell is outside its anchor range.");
    }
  }
  for (const cell of sheet.cells) {
    if (!cell.formula || cell.formula.kind === "array" || cell.formula.kind === "dynamic-array") {
      continue;
    }
    if (occupiedArrayCells.has(`${cell.row},${cell.col}`)) {
      invalidFile("An array formula range contains another formula anchor.");
    }
  }
}

function assertSheetName(name: string, seenNames: Set<string>): void {
  if (
    name.length === 0
    || name.length > 31
    || /[\\/*?:\[\]]/.test(name)
    || name.startsWith("'")
    || name.endsWith("'")
  ) {
    invalidFile(`The worksheet name is invalid: ${JSON.stringify(name)}.`);
  }
  const folded = name.normalize("NFC").toLowerCase();
  if (seenNames.has(folded)) invalidFile("Worksheet names must be unique ignoring case.");
  seenNames.add(folded);
}

// Validate Excel's identifier syntax without rejecting characters that are
// represented through ST_Xstring. This is a validation view only; the original
// name reaches the field writer unchanged, and the adapter owns runtime policy.
function nameForValidation(value: string): string {
  return [...value].map(character => {
    const point = character.codePointAt(0)!;
    return point < 0x20 || point === 0xfffe || point === 0xffff || point >= 0xd800 && point <= 0xdfff ? "_" : character;
  }).join("");
}

function assertText(value: string): void {
  if ([...value].length > MAX_XLSX_CELL_TEXT_LENGTH) {
    invalidFile("A cell string exceeds Excel's supported length.");
  }
}

/** Fixed field order keeps deduplication independent of caller object construction. */
function sharedStringKey(value: Extract<XlsxCoreCellValue, {kind: "string"}>): string {
  return JSON.stringify([value.value, value.runs?.map(run => [run.text, run.font === undefined ? null : [
    run.font.bold, run.font.italic, run.font.strikethrough, run.font.underline, run.font.vertAlign,
    run.font.size, run.font.color === undefined ? null : colorSpecKey(run.font.color), run.font.family,
    run.font.outline, run.font.shadow, run.font.condense, run.font.extend,
  ]])]);
}

function validateTextRuns(cell: XlsxCoreCellRecord): void {
  const value = cell.value;
  const runs = (value as {runs?: readonly XlsxCoreTextRun[]} | undefined)?.runs;
  if (runs === undefined) return;
  if (cell.formula !== undefined || value?.kind !== "string") invalidFile("Rich text runs require a literal string cell.");
  let text = "";
  for (const run of runs) {
    if (typeof run.text !== "string" || run.text.length === 0) invalidFile("Rich text runs must have non-empty text.");
    if (run.font?.size !== undefined && (!Number.isFinite(run.font.size) || run.font.size <= 0)) invalidFile("A rich text font size must be finite and positive.");
    text += run.text;
  }
  if (text !== value.value) invalidFile("Rich text runs disagree with the cell string.");
}

function stringText(value: Extract<XlsxCoreCellValue, {kind: "string"}>): XmlWriteNode[] {
  const text = (value: string): XmlElementNode => ({...textElement("t", value), attributes: [
    {name: {prefix: "xml", localName: "space", namespaceUri: "http://www.w3.org/XML/1998/namespace"}, value: "preserve"},
  ]});
  if (value.runs === undefined) return [text(value.value)];
  return value.runs.map(run => {
    const font = run.font;
    return element("r", [], [
      ...(font === undefined ? [] : [element("rPr", [], [
        ...(font.bold ? [element("b")] : []),
        ...(font.italic ? [element("i")] : []),
        ...(font.strikethrough ? [element("strike")] : []),
        ...(font.underline && font.underline !== "none" ? [element("u", font.underline === "single" ? [] : [plainAttribute("val", font.underline)])] : []),
        ...(font.vertAlign && font.vertAlign !== "baseline" ? [element("vertAlign", [plainAttribute("val", font.vertAlign)])] : []),
        ...(font.size !== undefined ? [element("sz", [plainAttribute("val", String(font.size))])] : []),
        ...(font.color !== undefined ? [colorElement("color", font.color)] : []),
        ...(font.family !== undefined ? [element("rFont", [plainAttribute("val", font.family)])] : []),
        ...(["outline", "shadow", "condense", "extend"] as const).flatMap(key => font[key] ? [element(key)] : []),
      ])]),
      text(run.text),
    ]);
  });
}

function collectSharedStrings(workbook: XlsxCoreWorkbookRecord): SharedStringTable {
  const entries: SharedStringTable["entries"] = [];
  const indexByValue = new Map<string, number>();
  let count = 0;
  for (const sheet of workbook.sheets) {
    for (const cell of sheet.cells) {
      validateTextRuns(cell);
      if (cell.formula || cell.value?.kind !== "string" || cell.stringStorage === "inline") continue;
      assertText(cell.value.value);
      count += 1;
      const key = sharedStringKey(cell.value);
      if (!indexByValue.has(key)) {
        indexByValue.set(key, entries.length);
        entries.push(cell.value);
      }
    }
  }
  return { count, entries, indexByValue };
}

function formulaAttributes(cell: XlsxCoreCellRecord): XmlWriteAttribute[] {
  const formula = cell.formula;
  if (!formula || formula.kind === "ordinary") return [];
  const type = formula.kind === "data-table"
    ? "dataTable"
    : formula.kind === "dynamic-array" ? "array" : formula.kind;
  return [
    plainAttribute("t", type),
    ...(formula.reference ? [plainAttribute("ref", formula.reference)] : []),
    ...(formula.sharedIndex !== undefined
      ? [plainAttribute("si", String(formula.sharedIndex))]
      : []),
  ];
}

function serializedCellValue(
  value: XlsxCoreCellValue,
  formula: boolean,
  sharedStrings: SharedStringTable,
): { type?: string; text: string } {
  switch (value.kind) {
    case "string": {
      assertText(value.value);
      if (formula) return { type: "str", text: value.value };
      const index = sharedStrings.indexByValue.get(sharedStringKey(value));
      if (index === undefined) return invalidFile("A shared string was not registered.");
      return { type: "s", text: String(index) };
    }
    case "number":
      if (!Number.isFinite(value.value)) invalidFile("A numeric cell is not finite.");
      return { text: String(value.value) };
    case "boolean":
      return { type: "b", text: value.value ? "1" : "0" };
    case "date": {
      const timestamp = normalizeXlsxTimestamp(value.value)
        ?? invalidFile("A date cell must contain a valid ISO-8601 date-time.");
      return {
        type: "d",
        // SpreadsheetML's date cell lexical form does not permit a timezone suffix.
        // The format-native model remains canonical UTC and the reader restores `Z`.
        text: timestamp.slice(0, -1),
      };
    }
    case "error":
      if (!/^#[A-Z0-9/?!]+$/.test(value.value)) invalidFile("A cell error value is invalid.");
      return { type: "e", text: value.value };
  }
}

function writeCell(
  cell: XlsxCoreCellRecord,
  sharedStrings: SharedStringTable,
  styleCount: number,
): XmlElementNode {
  const reference = cellReference(cell.row, cell.col);
  const styleIndex = cell.styleIndex ?? 0;
  if (!Number.isInteger(styleIndex) || styleIndex < 0 || styleIndex >= styleCount) {
    invalidFile("A cell references a missing cell style.");
  }
  const formulaExpression = cell.formula?.expression === null
    || cell.formula?.expression === undefined
    ? cell.formula?.expression
    : serializeSpreadsheetFormula(cell.formula.expression);
  if (formulaExpression && [...formulaExpression].length > MAX_XLSX_FORMULA_LENGTH) {
    invalidFile("A cell formula exceeds Excel's supported length.");
  }
  if (cell.stringStorage === "inline" && (cell.formula || cell.value?.kind !== "string"))
    invalidFile("Inline string storage requires a literal string cell.");
  const inlineValue = cell.stringStorage === "inline" && cell.value?.kind === "string" ? cell.value : undefined;
  if (inlineValue !== undefined) assertText(inlineValue.value);
  const serializedValue = cell.value && inlineValue === undefined
    ? serializedCellValue(cell.value, cell.formula !== undefined, sharedStrings)
    : undefined;
  const attributes = [
    plainAttribute("r", reference),
    ...(cell.formula?.kind === "dynamic-array" ? [plainAttribute("cm", "1")] : []),
    ...(styleIndex > 0
      ? [plainAttribute("s", String(styleIndex))]
      : []),
    ...(inlineValue !== undefined ? [plainAttribute("t", "inlineStr")]
      : serializedValue?.type ? [plainAttribute("t", serializedValue.type)] : []),
  ];
  const children: XmlWriteNode[] = [];
  if (cell.formula) {
    children.push(element(
      "f",
      formulaAttributes(cell),
      formulaExpression === null
        ? []
        : [{ type: "text", value: formulaExpression ?? "" }],
    ));
  }
  if (inlineValue !== undefined) children.push(element("is", [], stringText(inlineValue)));
  if (serializedValue) children.push(textElement("v", serializedValue.text));
  return element("c", attributes, children);
}

function worksheetDimension(sheet: XlsxCoreWorksheetRecord): string {
  let maxRow = 0;
  let maxCol = 0;
  for (const cell of sheet.cells) {
    maxRow = Math.max(maxRow, cell.row);
    maxCol = Math.max(maxCol, cell.col);
  }
  for (const merge of sheet.merges) {
    maxRow = Math.max(maxRow, merge.end.row);
    maxCol = Math.max(maxCol, merge.end.col);
  }
  for (const column of sheet.columns) maxCol = Math.max(maxCol, column.max);
  for (const row of sheet.rows) maxRow = Math.max(maxRow, row.index);
  if (sheet.autoFilter) {
    maxRow = Math.max(maxRow, sheet.autoFilter.range.end.row);
    maxCol = Math.max(maxCol, sheet.autoFilter.range.end.col);
  }
  for (const table of sheet.tables ?? []) {
    maxRow = Math.max(maxRow, table.range.end.row);
    maxCol = Math.max(maxCol, table.range.end.col);
  }
  for (const hyperlink of sheet.hyperlinks ?? []) {
    maxRow = Math.max(maxRow, hyperlink.range.end.row);
    maxCol = Math.max(maxCol, hyperlink.range.end.col);
  }
  for (const note of sheet.notes ?? []) {
    maxRow = Math.max(maxRow, note.row);
    maxCol = Math.max(maxCol, note.col);
  }
  for (const comment of sheet.threadedComments ?? []) {
    maxRow = Math.max(maxRow, comment.row);
    maxCol = Math.max(maxCol, comment.col);
  }
  const end = cellReference(maxRow, maxCol);
  return end === "A1" ? "A1" : `A1:${end}`;
}

function writeAutoFilter(
  filter: XlsxCoreAutoFilterRecord,
  differentialStyleCount: number,
  hideButtons = false,
): XmlElementNode {
  const range = filter.range;
  const seenColumns = new Set<number>();
  const columns = filter.columns.map((column) => {
    if (
      !Number.isInteger(column.col)
      || column.col < range.start.col
      || column.col > range.end.col
      || seenColumns.has(column.col)
    ) invalidFile("An auto-filter contains an invalid or duplicate column.");
    seenColumns.add(column.col);
    const criterion = column.criterion;
    let child: XmlElementNode;
    if (criterion.kind === "values") {
      child = element("filters", [
        ...(criterion.includeBlank ? [plainAttribute("blank", "1")] : []),
      ], [
        ...criterion.values.map((value) => element("filter", [plainAttribute("val", value)])),
        ...(criterion.dateGroups ?? []).map(group => {
          if (!group || !isFilterDateGroup(group as unknown as Record<string, unknown>)) invalidFile("An auto-filter contains an invalid date group.");
          return element("dateGroupItem", [plainAttribute("dateTimeGrouping", group.grouping),
            ...dateGroupFields.slice(0, dateGroupFields.indexOf(group.grouping) + 1).map(field => plainAttribute(field, String(group[field])))]);
        }),
      ]);
    } else if (criterion.kind === "custom") {
      if (criterion.criteria.length < 1 || criterion.criteria.length > 2) {
        invalidFile("A custom auto-filter must contain one or two criteria.");
      }
      child = element("customFilters", [
        ...(criterion.join === "and" ? [plainAttribute("and", "1")] : []),
      ], criterion.criteria.map((entry) => element("customFilter", [
        ...(entry.operator === "equal"
          ? []
          : [plainAttribute("operator", entry.operator)]),
        plainAttribute("val", entry.value),
      ])));
    } else {
      if (
        !Number.isInteger(criterion.differentialStyleIndex)
        || criterion.differentialStyleIndex < 0
        || criterion.differentialStyleIndex >= differentialStyleCount
      ) invalidFile("A color auto-filter references a missing differential style.");
      child = element("colorFilter", [
        plainAttribute("dxfId", String(criterion.differentialStyleIndex)),
        plainAttribute("cellColor", criterion.target === "fill" ? "1" : "0"),
      ]);
    }
    return element("filterColumn", [
      plainAttribute("colId", String(column.col - range.start.col)),
      ...(hideButtons ? [plainAttribute("hiddenButton", "1")] : []),
    ], [child]);
  });
  if (hideButtons) {
    for (let col = range.start.col; col <= range.end.col; col++) {
      if (!seenColumns.has(col)) columns.push(element("filterColumn", [
        plainAttribute("colId", String(col - range.start.col)), plainAttribute("hiddenButton", "1"),
      ], []));
    }
  }
  const sort = filter.sort;
  if (sort) {
    if (!Number.isInteger(sort.col) || sort.col < range.start.col || sort.col > range.end.col) {
      invalidFile("An auto-filter sort references a column outside its range.");
    }
    if (
      sort.kind === "color"
      && (
        !Number.isInteger(sort.differentialStyleIndex)
        || sort.differentialStyleIndex < 0
        || sort.differentialStyleIndex >= differentialStyleCount
      )
    ) invalidFile("A color sort references a missing differential style.");
    const firstDataRow = Math.min(range.start.row + 1, range.end.row);
    const sortReference = `${cellReference(firstDataRow, sort.col)}:${cellReference(range.end.row, sort.col)}`;
    columns.push(element("sortState", [plainAttribute("ref", mergeReference(range))], [
      element("sortCondition", [
        plainAttribute("ref", sortReference),
        ...(sort.kind === "value" && sort.order === "desc"
          ? [plainAttribute("descending", "1")]
          : []),
        ...(sort.kind === "color"
          ? [
              plainAttribute("sortBy", sort.target === "fill" ? "cellColor" : "fontColor"),
              plainAttribute("dxfId", String(sort.differentialStyleIndex)),
            ]
          : []),
      ]),
    ]));
  }
  return element("autoFilter", [plainAttribute("ref", mergeReference(range))], columns);
}

function writeSheetViews(sheet: XlsxCoreWorksheetRecord): XmlElementNode {
  const frozen = sheet.frozenRows > 0 || sheet.frozenColumns > 0;
  const pane = frozen
    ? element("pane", [
        ...(sheet.frozenColumns > 0
          ? [plainAttribute("xSplit", String(sheet.frozenColumns))]
          : []),
        ...(sheet.frozenRows > 0
          ? [plainAttribute("ySplit", String(sheet.frozenRows))]
          : []),
        plainAttribute(
          "topLeftCell",
          cellReference(sheet.frozenRows, sheet.frozenColumns),
        ),
        plainAttribute(
          "activePane",
          sheet.frozenRows > 0 && sheet.frozenColumns > 0
            ? "bottomRight"
            : sheet.frozenRows > 0 ? "bottomLeft" : "topRight",
        ),
        plainAttribute("state", "frozen"),
      ])
    : null;
  return element("sheetViews", [], [
    element("sheetView", [
      plainAttribute("workbookViewId", "0"),
      plainAttribute("showGridLines", sheet.showGridlines ? "1" : "0"),
      ...(sheet.showZeros === false ? [plainAttribute("showZeros", "0")] : []),
      ...(sheet.zoomScale === undefined ? [] : [plainAttribute("zoomScale", sheet.zoomScale)]),
      ...(sheet.zoomScaleNormal === undefined ? [] : [plainAttribute("zoomScaleNormal", sheet.zoomScaleNormal)]),
      ...(sheet.view === undefined ? [] : [plainAttribute("view", sheet.view)]),
    ], pane ? [pane] : []),
  ]);
}

function assertColumnDimension(dimension: XlsxCoreColumnDimensionRecord): void {
  if (
    !Number.isInteger(dimension.min)
    || !Number.isInteger(dimension.max)
    || dimension.min < 0
    || dimension.max < dimension.min
    || dimension.max >= MAX_XLSX_COLUMNS
  ) invalidFile("A column dimension is outside the XLSX grid.");
  if (dimension.width !== undefined && (!Number.isFinite(dimension.width) || dimension.width < 0)) {
    invalidFile("A column width must be a non-negative number.");
  }
  if (
    dimension.outlineLevel !== undefined
    && (!Number.isInteger(dimension.outlineLevel)
      || dimension.outlineLevel < 1
      || dimension.outlineLevel > 7)
  ) invalidFile("A column outline level must be between 1 and 7.");
}

function assertRowDimension(dimension: XlsxCoreRowDimensionRecord): void {
  if (!Number.isInteger(dimension.index) || dimension.index < 0 || dimension.index >= MAX_XLSX_ROWS) {
    invalidFile("A row dimension is outside the XLSX grid.");
  }
  if (dimension.height !== undefined && (!Number.isFinite(dimension.height) || dimension.height < 0)) {
    invalidFile("A row height must be a non-negative number.");
  }
  if (
    dimension.outlineLevel !== undefined
    && (!Number.isInteger(dimension.outlineLevel)
      || dimension.outlineLevel < 1
      || dimension.outlineLevel > 7)
  ) invalidFile("A row outline level must be between 1 and 7.");
}

function assertAxisStyle(styleIndex: number | undefined, styleCount: number): void {
  if (styleIndex !== undefined && (!Number.isInteger(styleIndex) || styleIndex < 0 || styleIndex >= styleCount))
    invalidFile("An axis style index is outside the workbook style table.");
}

function writeColumns(sheet: XlsxCoreWorksheetRecord, styleCount: number): XmlElementNode | null {
  if (sheet.columns.length === 0) return null;
  return element("cols", [], sheet.columns.map((dimension) => {
    assertColumnDimension(dimension);
    assertAxisStyle(dimension.styleIndex, styleCount);
    return element("col", [
      plainAttribute("min", String(dimension.min + 1)),
      plainAttribute("max", String(dimension.max + 1)),
      ...(dimension.styleIndex !== undefined ? [plainAttribute("style", String(dimension.styleIndex))] : []),
      ...(dimension.width !== undefined
        ? [plainAttribute("width", String(dimension.width)), plainAttribute("customWidth", "1")]
        : []),
      ...(dimension.hidden ? [plainAttribute("hidden", "1")] : []),
      ...(dimension.outlineLevel !== undefined
        ? [plainAttribute("outlineLevel", String(dimension.outlineLevel))]
        : []),
      ...(dimension.collapsed ? [plainAttribute("collapsed", "1")] : []),
    ]);
  }));
}

function writeTableFormula(localName: string, formula: string): XmlElementNode {
  if (!formula || formula.startsWith("=")) {
    invalidFile("A core table formula must be stored without a leading equals sign.");
  }
  const serialized = serializeSpreadsheetFormula(formula);
  if ([...serialized].length > MAX_XLSX_FORMULA_LENGTH) {
    invalidFile("A table formula exceeds Excel's supported length.");
  }
  return textElement(localName, serialized);
}

function writeTable(table: XlsxCoreTableRecord, differentialStyleCount: number): Uint8Array {
  if (!Number.isInteger(table.id) || table.id < 1 || table.id > MAX_UNSIGNED_INT) {
    invalidFile("A table id must be a positive unsigned integer.");
  }
  const validationName = nameForValidation(table.name);
  if (!isValidSpreadsheetTableName(validationName) || validationName !== validationName.trim()) {
    invalidFile(`A table has an invalid name: ${JSON.stringify(table.name)}.`);
  }
  const rangeReference = mergeReference(table.range);
  const width = table.range.end.col - table.range.start.col + 1;
  if (table.columns.length !== width) {
    invalidFile(`Table ${JSON.stringify(table.name)} column metadata does not match its range.`);
  }
  if (
    table.range.end.row - table.range.start.row + 1
    < Number(table.hasHeaders) + Number(table.showTotals)
  ) invalidFile(`Table ${JSON.stringify(table.name)} does not contain its header and totals rows.`);
  if (table.showFilterButtons && !table.hasHeaders) {
    invalidFile(`Table ${JSON.stringify(table.name)} cannot show filters without a header row.`);
  }
  const seenColumnIds = new Set<number>();
  const seenColumnNames = new Set<string>();
  const columnNodes = table.columns.map((column, index) => {
    if (
      !Number.isInteger(column.id)
      || column.id < 1
      || column.id > MAX_UNSIGNED_INT
      || seenColumnIds.has(column.id)
    ) {
      invalidFile(`Table ${JSON.stringify(table.name)} has an invalid or duplicate column id.`);
    }
    const validationName = nameForValidation(column.name);
    if (!validationName || validationName !== validationName.trim()) {
      invalidFile(`Table ${JSON.stringify(table.name)} has an invalid column name.`);
    }
    const normalizedName = column.name.normalize("NFC").toLowerCase();
    if (seenColumnNames.has(normalizedName)) {
      invalidFile(`Table ${JSON.stringify(table.name)} has duplicate column names.`);
    }
    seenColumnIds.add(column.id);
    seenColumnNames.add(normalizedName);
    if (column.totalFunction === "custom" && !column.totalFormula) {
      invalidFile(`Table ${JSON.stringify(table.name)} has a custom total without a formula.`);
    }
    if (column.totalFormula && column.totalFunction !== "custom") {
      invalidFile(`Table ${JSON.stringify(table.name)} has a total formula without the custom total function.`);
    }
    return element("tableColumn", [
      plainAttribute("id", String(column.id)),
      plainAttribute("name", column.name),
      ...(column.totalFunction
        ? [plainAttribute("totalsRowFunction", column.totalFunction)]
        : []),
      ...(table.showTotals && index === 0 && !column.totalFunction && !column.totalFormula
        ? [plainAttribute("totalsRowLabel", "Total")]
        : []),
    ], [
      ...(column.calculatedFormula
        ? [writeTableFormula("calculatedColumnFormula", column.calculatedFormula)]
        : []),
      ...(column.totalFormula
        ? [writeTableFormula("totalsRowFormula", column.totalFormula)]
        : []),
    ]);
  });
  const filterEndRow = table.range.end.row - (table.showTotals ? 1 : 0);
  const filterRange: XlsxCoreMergeRecord = {
    start: table.range.start,
    end: { row: filterEndRow, col: table.range.end.col },
  };
  if (table.autoFilter && !table.hasHeaders) {
    invalidFile(`Table ${JSON.stringify(table.name)} cannot contain an auto-filter without headers.`);
  }
  if (table.autoFilter && mergeReference(table.autoFilter.range) !== mergeReference(filterRange)) {
    invalidFile(`Table ${JSON.stringify(table.name)} has an auto-filter range outside its data bounds.`);
  }
  return writeXml(element("table", [
    plainAttribute("id", String(table.id)),
    plainAttribute("name", table.name),
    plainAttribute("displayName", table.name),
    plainAttribute("ref", rangeReference),
    plainAttribute("headerRowCount", table.hasHeaders ? "1" : "0"),
    plainAttribute("totalsRowCount", table.showTotals ? "1" : "0"),
  ], [
    ...(table.showFilterButtons || table.autoFilter
      ? [writeAutoFilter(
          table.autoFilter ?? { range: filterRange, columns: [] },
          differentialStyleCount,
          !table.showFilterButtons,
        )]
      : []),
    element("tableColumns", [plainAttribute("count", String(columnNodes.length))], columnNodes),
    element("tableStyleInfo", [
      ...(table.style.name ? [plainAttribute("name", table.style.name)] : []),
      plainAttribute("showFirstColumn", table.style.firstColumn ? "1" : "0"),
      plainAttribute("showLastColumn", table.style.lastColumn ? "1" : "0"),
      plainAttribute("showRowStripes", table.style.bandedRows ? "1" : "0"),
      plainAttribute("showColumnStripes", table.style.bandedColumns ? "1" : "0"),
    ]),
  ]));
}

function writeWorksheet(
  sheet: XlsxCoreWorksheetRecord,
  sharedStrings: SharedStringTable,
  styleCount: number,
  differentialStyleCount: number,
  tableAssignments: readonly TablePartAssignment[],
  hyperlinkAssignments: readonly HyperlinkRelationshipAssignment[],
  noteAssignment: NotePartAssignment | undefined,
  drawingAssignment: DrawingPartAssignment | undefined,
): Uint8Array {
  validateFormulaFamilies(sheet);
  const seenCells = new Set<string>();
  const rows = new Map<number, XlsxCoreCellRecord[]>();
  for (const cell of sheet.cells) {
    cellReference(cell.row, cell.col);
    const key = `${cell.row},${cell.col}`;
    if (seenCells.has(key)) invalidFile(`Worksheet ${JSON.stringify(sheet.name)} contains a duplicate cell.`);
    seenCells.add(key);
    const row = rows.get(cell.row) ?? [];
    row.push(cell);
    rows.set(cell.row, row);
  }
  const rowDimensions = new Map<number, XlsxCoreRowDimensionRecord>();
  for (const dimension of sheet.rows) {
    assertRowDimension(dimension);
    assertAxisStyle(dimension.styleIndex, styleCount);
    if (rowDimensions.has(dimension.index)) invalidFile("A worksheet contains a duplicate row dimension.");
    rowDimensions.set(dimension.index, dimension);
    if (!rows.has(dimension.index)) rows.set(dimension.index, []);
  }
  const rowNodes = [...rows]
    .sort(([left], [right]) => left - right)
    .map(([row, cells]) => {
      const dimension = rowDimensions.get(row);
      return element(
        "row",
        [
          plainAttribute("r", String(row + 1)),
          ...(dimension?.styleIndex !== undefined
            ? [plainAttribute("s", String(dimension.styleIndex)), plainAttribute("customFormat", "1")] : []),
          ...(dimension?.height !== undefined
            ? [plainAttribute("ht", String(dimension.height)), plainAttribute("customHeight", "1")]
            : []),
          ...(dimension?.hidden ? [plainAttribute("hidden", "1")] : []),
          ...(dimension?.outlineLevel !== undefined
            ? [plainAttribute("outlineLevel", String(dimension.outlineLevel))]
            : []),
          ...(dimension?.collapsed ? [plainAttribute("collapsed", "1")] : []),
        ],
        cells
          .sort((left, right) => left.col - right.col)
          .map((cell) => writeCell(cell, sharedStrings, styleCount)),
      );
    });
  const mergeNodes = sheet.merges.map((merge) => (
    element("mergeCell", [plainAttribute("ref", mergeReference(merge))])
  ));
  const conditionalFormats = writeSpreadsheetMlConditionalFormats(
    sheet.conditionalFormats ?? [],
    differentialStyleCount,
  );
  const dataValidations = writeSpreadsheetMlDataValidations(sheet.dataValidations ?? []);
  const hyperlinks = writeSpreadsheetMlHyperlinks(
    sheet.hyperlinks ?? [],
    new Map(hyperlinkAssignments.map((assignment) => (
      [assignment.recordIndex, assignment.relationshipId] as const
    ))),
  );
  const columns = writeColumns(sheet, styleCount);
  const print = sheet.printSettings
    ? writeSpreadsheetMlPrintElements(sheet.printSettings)
    : undefined;
  let tabColor: string | undefined;
  if (sheet.tabColor !== undefined) {
    const normalized = sheet.tabColor.trim();
    if (!/^#[0-9a-f]{6}$/i.test(normalized)) {
      invalidFile(`Worksheet ${JSON.stringify(sheet.name)} has an invalid tab color.`);
    }
    tabColor = normalized.slice(1).toUpperCase();
  }
  const sheetProperties = tabColor || print?.sheetProperties
    ? element("sheetPr", [], [
        ...(tabColor
          ? [element("tabColor", [plainAttribute("rgb", `FF${tabColor}`)])]
          : []),
        ...(print?.sheetProperties?.children ?? []),
      ])
    : undefined;
  const protection = sheet.protection
    ? writeSpreadsheetMlWorksheetProtection(sheet.protection)
    : undefined;
  const root = element("worksheet", [], [
    ...(sheetProperties ? [sheetProperties] : []),
    element("dimension", [plainAttribute("ref", worksheetDimension(sheet))]),
    writeSheetViews(sheet),
    ...(sheet.defaultRowHeight !== undefined
      ? [element("sheetFormatPr", [
          plainAttribute("defaultRowHeight", String(sheet.defaultRowHeight)),
          ...(sheet.customHeight !== undefined ? [plainAttribute("customHeight", sheet.customHeight ? "1" : "0")] : []),
          ...(sheet.zeroHeight !== undefined ? [plainAttribute("zeroHeight", sheet.zeroHeight ? "1" : "0")] : []),
        ])]
      : []),
    ...(columns ? [columns] : []),
    element("sheetData", [], rowNodes),
    ...(protection ? [protection.sheetProtection] : []),
    ...(protection?.protectedRanges ? [protection.protectedRanges] : []),
    ...(sheet.autoFilter
      ? [writeAutoFilter(sheet.autoFilter, differentialStyleCount)]
      : []),
    ...(mergeNodes.length > 0
      ? [element("mergeCells", [plainAttribute("count", String(mergeNodes.length))], mergeNodes)]
      : []),
    ...conditionalFormats.standard,
    ...(dataValidations.standard ? [dataValidations.standard] : []),
    ...(hyperlinks ? [hyperlinks] : []),
    ...(print
      ? [
          print.printOptions,
          print.pageMargins,
          print.pageSetup,
          ...(print.headerFooter ? [print.headerFooter] : []),
          ...(print.rowBreaks ? [print.rowBreaks] : []),
          ...(print.columnBreaks ? [print.columnBreaks] : []),
        ]
      : []),
    ...(drawingAssignment
      ? [element("drawing", [relationshipAttribute("id", drawingAssignment.relationshipId)])]
      : []),
    ...(noteAssignment
      ? [element("legacyDrawing", [relationshipAttribute("id", noteAssignment.vmlRelationshipId)])]
      : []),
    ...(tableAssignments.length > 0
      ? [element("tableParts", [plainAttribute("count", String(tableAssignments.length))],
          tableAssignments.map((assignment) => element("tablePart", [
            relationshipAttribute("id", assignment.relationshipId),
          ])))]
      : []),
    ...(conditionalFormats.extension || dataValidations.extension
      ? [element("extLst", [], [
          ...(conditionalFormats.extension?.children ?? []),
          ...(dataValidations.extension?.children ?? []),
        ])]
      : []),
  ]);
  return writeXml({
    ...root,
    namespaces: [
      {prefix: "r", namespaceUri: DOCUMENT_RELATIONSHIPS_NAMESPACE},
      {prefix: "x14", namespaceUri: "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"},
      {prefix: "xm", namespaceUri: "http://schemas.microsoft.com/office/excel/2006/main"},
    ],
  });
}

function writeWorkbook(
  workbook: XlsxCoreWorkbookRecord,
  pivotCaches: readonly PivotCachePartAssignment[],
): Uint8Array {
  const activeSheetIndex = workbook.sheets.findIndex((sheet) => sheet.visibility === "visible");
  if (activeSheetIndex < 0) invalidFile("An XLSX workbook must contain at least one visible worksheet.");
  const calculationMode = workbook.calculationMode === "automatic"
    ? "auto"
    : workbook.calculationMode === "automatic-except-tables" ? "autoNoTable" : "manual";
  const sheetNodes = workbook.sheets.map((sheet, index) => element("sheet", [
    plainAttribute("name", sheet.name),
    plainAttribute("sheetId", String(index + 1)),
    relationshipAttribute("id", `rId${index + 1}`),
    ...(sheet.visibility === "visible"
      ? []
      : [plainAttribute("state", sheet.visibility === "very-hidden" ? "veryHidden" : "hidden")]),
  ]));
  const definedNames = writeDefinedNames([
    ...(workbook.definedNames ?? []),
    ...createSpreadsheetMlPrintDefinedNames(workbook.sheets),
  ], workbook.sheets.length);
  const root = element("workbook", [], [
    element("workbookPr", [
      plainAttribute("date1904", workbook.dateSystem === "1904" ? "1" : "0"),
    ]),
    element("bookViews", [], [
      element("workbookView", [plainAttribute("activeTab", String(activeSheetIndex))]),
    ]),
    element("sheets", [], sheetNodes),
    ...(definedNames ? [definedNames] : []),
    element("calcPr", [
      plainAttribute("calcMode", calculationMode),
      plainAttribute("fullCalcOnLoad", workbook.fullCalculationOnLoad ? "1" : "0"),
    ]),
    ...(pivotCaches.length > 0
      ? [element("pivotCaches", [], pivotCaches.map((assignment) => element("pivotCache", [
          plainAttribute("cacheId", String(assignment.cache.cacheId)),
          relationshipAttribute("id", assignment.workbookRelationshipId),
        ])))]
      : []),
  ]);
  return writeXml({
    ...root,
    namespaces: [
      {prefix: "r", namespaceUri: DOCUMENT_RELATIONSHIPS_NAMESPACE},
    ],
  });
}

function writeDefinedNames(
  definedNames: readonly XlsxCoreDefinedNameRecord[],
  sheetCount: number,
): XmlElementNode | undefined {
  if (definedNames.length === 0) return undefined;
  const seen = new Set<string>();
  const nodes = definedNames.map((definedName) => {
    const validationName = nameForValidation(definedName.name);
    if (!isValidNamedRangeName(validationName) || validationName !== validationName.trim()) {
      invalidFile(`A workbook defined name is invalid: ${JSON.stringify(definedName.name)}.`);
    }
    if (
      !definedName.expression
      || definedName.expression !== definedName.expression.trim()
      || definedName.expression.startsWith("=")
      || definedName.expression.length > MAX_XLSX_FORMULA_LENGTH
    ) {
      invalidFile(`Workbook defined name ${JSON.stringify(definedName.name)} has an invalid expression.`);
    }
    if (
      definedName.localSheetIndex !== undefined
      && (
        !Number.isInteger(definedName.localSheetIndex)
        || definedName.localSheetIndex < 0
        || definedName.localSheetIndex >= sheetCount
      )
    ) {
      invalidFile(`Workbook defined name ${JSON.stringify(definedName.name)} has an invalid local sheet index.`);
    }
    if ((definedName.comment?.length ?? 0) > MAX_XLSX_DEFINED_NAME_COMMENT_LENGTH) {
      invalidFile(`Workbook defined name ${JSON.stringify(definedName.name)} has an overlong comment.`);
    }
    const key = `${definedName.localSheetIndex ?? "workbook"}:${definedName.name.normalize("NFC").toLowerCase()}`;
    if (seen.has(key)) invalidFile("A workbook contains duplicate defined names in the same scope.");
    seen.add(key);
    return element("definedName", [
      plainAttribute("name", definedName.name),
      ...(definedName.localSheetIndex !== undefined
        ? [plainAttribute("localSheetId", String(definedName.localSheetIndex))]
        : []),
      ...(definedName.hidden ? [plainAttribute("hidden", "1")] : []),
      ...(definedName.comment !== undefined
        ? [plainAttribute("comment", definedName.comment)]
        : []),
    ], [{ type: "text", value: definedName.expression }]);
  });
  return element("definedNames", [], nodes);
}

function writeSharedStrings(table: SharedStringTable): Uint8Array {
  return writeXml(element("sst", [
    plainAttribute("count", String(table.count)),
    plainAttribute("uniqueCount", String(table.entries.length)),
  ], table.entries.map(value => element("si", [], stringText(value)))));
}

export function encodeXlsxCoreWorkbook(workbook: XlsxCoreWorkbookRecord, onWarning?: (warning: XlsxWarning) => void): OoxmlPackage {
  const reportedFields = new Set<string>();
  function reportField(kind: string, sheetName?: string): void {
    if (reportedFields.has(kind)) return;
    reportedFields.add(kind);
    onWarning?.({code: "unsupported-content", message: `Replaced forbidden XML characters in ${kind} with U+FFFD during export.`, ...(sheetName === undefined ? {} : {sheetName})});
  }
  validateXlsxCoreWorkbookModel(workbook);
  if (workbook.sheets.length === 0) {
    throw new XlsxWorkbookFormatError(
      "empty-workbook",
      "A workbook must contain at least one worksheet before XLSX export.",
    );
  }
  const seenNames = new Set<string>();
  for (const sheet of workbook.sheets) assertSheetName(sheet.name, seenNames);
  if (!workbook.sheets.some((sheet) => sheet.visibility === "visible")) {
    invalidFile("At least one worksheet must be visible.");
  }

  let nextTablePart = 1;
  const usedTableIds = new Set<number>();
  const usedTableNames = new Set(
    (workbook.definedNames ?? []).map((definedName) => (
      definedName.name.normalize("NFC").toLowerCase()
    )),
  );
  const tableAssignmentsBySheet = workbook.sheets.map((sheet) => {
    const tables = sheet.tables ?? [];
    for (let index = 0; index < tables.length; index += 1) {
      const table = tables[index]!;
      const normalizedName = table.name.normalize("NFC").toLowerCase();
      if (usedTableIds.has(table.id) || usedTableNames.has(normalizedName)) {
        invalidFile("Table ids and names must be unique across the workbook and defined names.");
      }
      usedTableIds.add(table.id);
      usedTableNames.add(normalizedName);
      for (let previous = 0; previous < index; previous += 1) {
        if (rangesOverlap(table.range, tables[previous]!.range)) {
          invalidFile(`Worksheet ${JSON.stringify(sheet.name)} contains overlapping tables.`);
        }
      }
    }
    return tables.map((table, index): TablePartAssignment => ({
      table,
      partName: `xl/tables/table${nextTablePart++}.xml`,
      relationshipId: `rId${index + 1}`,
    }));
  });
  const tableAssignments = tableAssignmentsBySheet.flat();
  const hyperlinkAssignmentsBySheet = workbook.sheets.map((sheet, sheetIndex) => {
    let relationshipIndex = tableAssignmentsBySheet[sheetIndex]?.length ?? 0;
    return (sheet.hyperlinks ?? []).flatMap((record, recordIndex) => {
      if (!record.externalTarget) return [];
      relationshipIndex += 1;
      return [{
        recordIndex,
        relationshipId: `rId${relationshipIndex}`,
        target: writeXstringAttribute({localName: "Relationship", namespaceUri: "http://schemas.openxmlformats.org/package/2006/relationships"},
          {name: {localName: "Target"}, value: record.externalTarget}, kind => reportField(kind, sheet.name)).value,
      } satisfies HyperlinkRelationshipAssignment];
    });
  });
  let nextNotePart = 1;
  const noteAssignmentsBySheet = workbook.sheets.map((sheet, sheetIndex): NotePartAssignment | undefined => {
    if ((sheet.notes?.length ?? 0) === 0) return undefined;
    const relationshipIndex = (tableAssignmentsBySheet[sheetIndex]?.length ?? 0)
      + (hyperlinkAssignmentsBySheet[sheetIndex]?.length ?? 0);
    const partIndex = nextNotePart++;
    return {
      commentsPartName: `xl/comments${partIndex}.xml`,
      commentsRelationshipId: `rId${relationshipIndex + 1}`,
      vmlPartName: `xl/drawings/vmlDrawing${partIndex}.vml`,
      vmlRelationshipId: `rId${relationshipIndex + 2}`,
    };
  });
  const noteAssignments = noteAssignmentsBySheet.filter((assignment) => assignment !== undefined);
  let nextThreadedCommentPart = 1;
  const threadedCommentAssignmentsBySheet = workbook.sheets.map(
    (sheet, sheetIndex): ThreadedCommentPartAssignment | undefined => {
      if ((sheet.threadedComments?.length ?? 0) === 0) return undefined;
      const relationshipIndex = (tableAssignmentsBySheet[sheetIndex]?.length ?? 0)
        + (hyperlinkAssignmentsBySheet[sheetIndex]?.length ?? 0)
        + (noteAssignmentsBySheet[sheetIndex] ? 2 : 0);
      return {
        partName: `xl/threadedComments/threadedComment${nextThreadedCommentPart++}.xml`,
        relationshipId: `rId${relationshipIndex + 1}`,
      };
    },
  );
  const threadedCommentAssignments = threadedCommentAssignmentsBySheet.filter(
    (assignment) => assignment !== undefined,
  );
  let nextDrawingPart = 1;
  let nextChartPart = 1;
  let nextImagePart = 1;
  const drawingAssignmentsBySheet = workbook.sheets.map(
    (sheet, sheetIndex): DrawingPartAssignment | undefined => {
      const charts = sheet.charts ?? [];
      const images = sheet.images ?? [];
      if (charts.length === 0 && images.length === 0) return undefined;
      const relationshipIndex = (tableAssignmentsBySheet[sheetIndex]?.length ?? 0)
        + (hyperlinkAssignmentsBySheet[sheetIndex]?.length ?? 0)
        + (noteAssignmentsBySheet[sheetIndex] ? 2 : 0)
        + (threadedCommentAssignmentsBySheet[sheetIndex] ? 1 : 0);
      const drawingIndex = nextDrawingPart++;
      const candidates = [
        ...charts.map((record, sourceIndex) => ({
          kind: "chart" as const,
          record,
          sourceIndex,
        })),
        ...images.map((record, sourceIndex) => ({
          kind: "image" as const,
          record,
          sourceIndex,
        })),
      ].sort((left, right) => (
        left.record.zIndex - right.record.zIndex
        || left.kind.localeCompare(right.kind)
        || left.sourceIndex - right.sourceIndex
      ));
      const objects = candidates.map((candidate, index): DrawingObjectPartAssignment => {
        const relationshipId = `rId${index + 1}`;
        if (candidate.kind === "chart") {
          const chartIndex = nextChartPart++;
          return {
            kind: "chart",
            assignment: {
              chart: candidate.record,
              partName: `xl/charts/chart${chartIndex}.xml`,
              relationshipId,
              chartIndex,
            },
          };
        }
        validateImageBytes(candidate.record.data, candidate.record.contentType);
        const imageIndex = nextImagePart++;
        return {
          kind: "image",
          assignment: {
            image: candidate.record,
            partName: `xl/media/image${imageIndex}.${imageExtension(candidate.record.contentType)}`,
            relationshipId,
          },
        };
      });
      return {
        partName: `xl/drawings/drawing${drawingIndex}.xml`,
        relationshipId: `rId${relationshipIndex + 1}`,
        objects,
        charts: objects.flatMap((object) => (
          object.kind === "chart" ? [object.assignment] : []
        )),
        images: objects.flatMap((object) => (
          object.kind === "image" ? [object.assignment] : []
        )),
      };
    },
  );
  const drawingAssignments = drawingAssignmentsBySheet.filter(
    (assignment) => assignment !== undefined,
  );
  const chartAssignments = drawingAssignments.flatMap((assignment) => assignment.charts);
  const imageAssignments = drawingAssignments.flatMap((assignment) => assignment.images);
  const hasThreadedComments = threadedCommentAssignments.length > 0;
  const threadedCommentIds = new Set<string>();
  const threadedMentionIds = new Set<string>();
  for (const sheet of workbook.sheets) {
    for (const comment of sheet.threadedComments ?? []) {
      if (threadedCommentIds.has(comment.id)) {
        invalidFile("Threaded-comment IDs must be unique across the workbook.");
      }
      threadedCommentIds.add(comment.id);
      for (const mention of comment.mentions ?? []) {
        if (threadedMentionIds.has(mention.id)) {
          invalidFile("Threaded-comment mention IDs must be unique across the workbook.");
        }
        threadedMentionIds.add(mention.id);
      }
    }
  }

  const sharedStrings = collectSharedStrings(workbook);
  const hasSharedStrings = sharedStrings.entries.length > 0;
  const hasDynamicArrays = workbook.sheets.some((sheet) => (
    sheet.cells.some((cell) => cell.formula?.kind === "dynamic-array")
  ));
  const orderedPivotCaches = [...(workbook.pivotCaches ?? [])]
    .sort((left, right) => left.cacheId - right.cacheId);
  const pivotCacheIds = new Set<number>();
  for (const cache of orderedPivotCaches) {
    if (
      !Number.isInteger(cache.cacheId)
      || cache.cacheId < 0
      || cache.cacheId > MAX_UNSIGNED_INT
      || pivotCacheIds.has(cache.cacheId)
    ) invalidFile("PivotCache ids must be unique unsigned integers.");
    pivotCacheIds.add(cache.cacheId);
    if (!cache.source || cache.fields.length === 0 || !cache.records) {
      invalidFile(`PivotCache ${cache.cacheId} is incomplete for export.`);
    }
  }
  const workbookRelationshipCount = workbook.sheets.length
    + Number(hasSharedStrings)
    + 1
    + Number(hasDynamicArrays)
    + Number(hasThreadedComments);
  const pivotCacheAssignments = orderedPivotCaches.map((cache, index): PivotCachePartAssignment => ({
    cache,
    definitionPartName: `xl/pivotCache/pivotCacheDefinition${index + 1}.xml`,
    recordsPartName: `xl/pivotCache/pivotCacheRecords${index + 1}.xml`,
    recordsRelationshipId: "rId1",
    workbookRelationshipId: `rId${workbookRelationshipCount + index + 1}`,
  }));
  const pivotCacheAssignmentById = new Map(
    pivotCacheAssignments.map((assignment) => [assignment.cache.cacheId, assignment]),
  );
  let nextPivotTablePart = 1;
  const pivotTableAssignmentsBySheet = workbook.sheets.map((sheet, sheetIndex) => {
    const pivotTableNames = new Set<string>();
    const relationshipIndex = (tableAssignmentsBySheet[sheetIndex]?.length ?? 0)
      + (hyperlinkAssignmentsBySheet[sheetIndex]?.length ?? 0)
      + (noteAssignmentsBySheet[sheetIndex] ? 2 : 0)
      + (threadedCommentAssignmentsBySheet[sheetIndex] ? 1 : 0)
      + (drawingAssignmentsBySheet[sheetIndex] ? 1 : 0);
    return (sheet.pivotTables ?? []).map((pivotTable, index): PivotTablePartAssignment => {
      const cache = pivotCacheAssignmentById.get(pivotTable.cacheId);
      if (!cache) {
        invalidFile(`PivotTable ${JSON.stringify(pivotTable.name)} targets a missing PivotCache.`);
      }
      const normalizedName = pivotNameKey(pivotTable.name);
      if (!pivotTable.name.trim() || pivotTableNames.has(normalizedName)) {
        invalidFile("PivotTable names must be non-empty and unique per sheet.");
      }
      pivotTableNames.add(normalizedName);
      return {
        cache,
        partName: `xl/pivotTables/pivotTable${nextPivotTablePart++}.xml`,
        pivotTable,
        relationshipId: `rId${relationshipIndex + index + 1}`,
      };
    });
  });
  const pivotTableAssignments = pivotTableAssignmentsBySheet.flat();
  const contentTypes = createContentTypeRegistry({
    defaults: [
      ["rels", RELATIONSHIPS_CONTENT_TYPE],
      ["xml", "application/xml"],
      ...(noteAssignments.length > 0
        ? [["vml", VML_DRAWING_CONTENT_TYPE] as const]
        : []),
      ...[...new Map(imageAssignments.map((assignment) => (
        [imageExtension(assignment.image.contentType), assignment.image.contentType] as const
      ))).entries()],
    ],
    overrides: [
      ["xl/workbook.xml", WORKBOOK_CONTENT_TYPE],
      ...workbook.sheets.map((_, index) => (
        [`xl/worksheets/sheet${index + 1}.xml`, WORKSHEET_CONTENT_TYPE] as const
      )),
      ...(hasSharedStrings
        ? [["xl/sharedStrings.xml", SHARED_STRINGS_CONTENT_TYPE] as const]
        : []),
      ["xl/styles.xml", STYLES_CONTENT_TYPE],
      ["xl/theme/theme1.xml", "application/vnd.openxmlformats-officedocument.theme+xml"],
      ...(hasDynamicArrays
        ? [["xl/metadata.xml", SHEET_METADATA_CONTENT_TYPE] as const]
        : []),
      ...tableAssignments.map((assignment) => (
        [assignment.partName, TABLE_CONTENT_TYPE] as const
      )),
      ...noteAssignments.map((assignment) => (
        [assignment.commentsPartName, COMMENTS_CONTENT_TYPE] as const
      )),
      ...threadedCommentAssignments.map((assignment) => (
        [assignment.partName, THREADED_COMMENTS_CONTENT_TYPE] as const
      )),
      ...drawingAssignments.map((assignment) => (
        [assignment.partName, DRAWING_CONTENT_TYPE] as const
      )),
      ...chartAssignments.map((assignment) => (
        [assignment.partName, CHART_CONTENT_TYPE] as const
      )),
      ...pivotCacheAssignments.flatMap((assignment) => [
        [assignment.definitionPartName, PIVOT_CACHE_DEFINITION_CONTENT_TYPE] as const,
        [assignment.recordsPartName, PIVOT_CACHE_RECORDS_CONTENT_TYPE] as const,
      ]),
      ...pivotTableAssignments.map((assignment) => (
        [assignment.partName, PIVOT_TABLE_CONTENT_TYPE] as const
      )),
      ...(hasThreadedComments
        ? [["xl/persons/person.xml", COMMENT_PERSON_CONTENT_TYPE] as const]
        : []),
    ],
  });
  const rootRelationships = createRelationshipSet(null, [{
    id: "rId1",
    type: OFFICE_DOCUMENT_RELATIONSHIP,
    target: "xl/workbook.xml",
  }]);
  const workbookRelationships = createRelationshipSet("xl/workbook.xml", [
    ...workbook.sheets.map((_, index) => ({
      id: `rId${index + 1}`,
      type: WORKSHEET_RELATIONSHIP,
      target: `worksheets/sheet${index + 1}.xml`,
    })),
    ...(hasSharedStrings
      ? [{
          id: `rId${workbook.sheets.length + 1}`,
          type: SHARED_STRINGS_RELATIONSHIP,
          target: "sharedStrings.xml",
        }]
      : []),
    {
      id: `rId${workbook.sheets.length + (hasSharedStrings ? 2 : 1)}`,
      type: STYLES_RELATIONSHIP,
      target: "styles.xml",
    },
    ...(hasDynamicArrays
      ? [{
          id: `rId${workbook.sheets.length + (hasSharedStrings ? 3 : 2)}`,
          type: SHEET_METADATA_RELATIONSHIP,
          target: "metadata.xml",
        }]
      : []),
    ...(hasThreadedComments
      ? [{
          id: `rId${workbook.sheets.length + (hasSharedStrings ? 3 : 2) + (hasDynamicArrays ? 1 : 0)}`,
          type: COMMENT_PERSON_RELATIONSHIP,
          target: "persons/person.xml",
        }]
      : []),
    {id: "rIdTheme", type: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme", target: "theme/theme1.xml"},
    ...pivotCacheAssignments.map((assignment) => ({
      id: assignment.workbookRelationshipId,
      type: PIVOT_CACHE_DEFINITION_RELATIONSHIP,
      target: assignment.definitionPartName.slice("xl/".length),
    })),
  ]);
  const parts: Array<readonly [string, Uint8Array]> = [
    [CONTENT_TYPES_PART_NAME, writeContentTypes(contentTypes)],
    ["_rels/.rels", writeRelationships(rootRelationships)],
    ["xl/workbook.xml", writeWorkbook(workbook, pivotCacheAssignments)],
    ["xl/_rels/workbook.xml.rels", writeRelationships(workbookRelationships)],
    ...workbook.sheets.map((sheet, index) => (
      [
        `xl/worksheets/sheet${index + 1}.xml`,
        writeWorksheet(
          sheet,
          sharedStrings,
          workbook.styles.length,
          workbook.differentialStyles?.length ?? 0,
          tableAssignmentsBySheet[index] ?? [],
          hyperlinkAssignmentsBySheet[index] ?? [],
          noteAssignmentsBySheet[index],
          drawingAssignmentsBySheet[index],
        ),
      ] as const
    )),
    ...tableAssignmentsBySheet.flatMap((assignments, sheetIndex) => {
      const hyperlinkAssignments = hyperlinkAssignmentsBySheet[sheetIndex] ?? [];
      const noteAssignment = noteAssignmentsBySheet[sheetIndex];
      const threadedCommentAssignment = threadedCommentAssignmentsBySheet[sheetIndex];
      const drawingAssignment = drawingAssignmentsBySheet[sheetIndex];
      const pivotAssignments = pivotTableAssignmentsBySheet[sheetIndex] ?? [];
      if (
        assignments.length === 0
        && hyperlinkAssignments.length === 0
        && !noteAssignment
        && !threadedCommentAssignment
        && !drawingAssignment
        && pivotAssignments.length === 0
      ) return [];
      const sourcePartName = `xl/worksheets/sheet${sheetIndex + 1}.xml`;
      const relationshipSet = createRelationshipSet(
        sourcePartName,
        [
          ...assignments.map((assignment) => ({
            id: assignment.relationshipId,
            type: TABLE_RELATIONSHIP,
            target: `../tables/${assignment.partName.slice(assignment.partName.lastIndexOf("/") + 1)}`,
          })),
          ...hyperlinkAssignments.map((assignment) => ({
            id: assignment.relationshipId,
            type: HYPERLINK_RELATIONSHIP,
            target: assignment.target,
            targetMode: "external" as const,
          })),
          ...(noteAssignment
            ? [{
                id: noteAssignment.commentsRelationshipId,
                type: COMMENTS_RELATIONSHIP,
                target: `../${noteAssignment.commentsPartName.slice("xl/".length)}`,
              }, {
                id: noteAssignment.vmlRelationshipId,
                type: VML_DRAWING_RELATIONSHIP,
                target: `../${noteAssignment.vmlPartName.slice("xl/".length)}`,
              }]
            : []),
          ...(threadedCommentAssignment
            ? [{
                id: threadedCommentAssignment.relationshipId,
                type: THREADED_COMMENT_RELATIONSHIP,
                target: `../${threadedCommentAssignment.partName.slice("xl/".length)}`,
              }]
            : []),
          ...(drawingAssignment
            ? [{
                id: drawingAssignment.relationshipId,
                type: DRAWING_RELATIONSHIP,
                target: `../${drawingAssignment.partName.slice("xl/".length)}`,
              }]
            : []),
          ...pivotAssignments.map((assignment) => ({
            id: assignment.relationshipId,
            type: PIVOT_TABLE_RELATIONSHIP,
            target: `../pivotTables/${assignment.partName.slice(assignment.partName.lastIndexOf("/") + 1)}`,
          })),
        ],
      );
      return [[
        relationshipPartNameForSource(sourcePartName),
        writeRelationships(relationshipSet),
      ] as const];
    }),
    ...tableAssignments.map((assignment) => (
      [assignment.partName, writeTable(
        assignment.table,
        workbook.differentialStyles?.length ?? 0,
      )] as const
    )),
    ...pivotCacheAssignments.flatMap((assignment) => [
      [
        assignment.definitionPartName,
        writeSpreadsheetMlPivotCacheDefinition(
          assignment.cache,
          workbook.sheets.map((sheet) => sheet.name),
          assignment.recordsRelationshipId,
        ),
      ] as const,
      [
        assignment.recordsPartName,
        writeSpreadsheetMlPivotCacheRecords(assignment.cache),
      ] as const,
      [
        relationshipPartNameForSource(assignment.definitionPartName),
        writeRelationships(createRelationshipSet(assignment.definitionPartName, [{
          id: assignment.recordsRelationshipId,
          type: PIVOT_CACHE_RECORDS_RELATIONSHIP,
          target: assignment.recordsPartName.slice(assignment.recordsPartName.lastIndexOf("/") + 1),
        }])),
      ] as const,
    ]),
    ...pivotTableAssignments.flatMap((assignment) => [
      [
        assignment.partName,
        writeSpreadsheetMlPivotTableDefinition(assignment.pivotTable, assignment.cache.cache),
      ] as const,
      [
        relationshipPartNameForSource(assignment.partName),
        writeRelationships(createRelationshipSet(assignment.partName, [{
          id: "rId1",
          type: PIVOT_CACHE_DEFINITION_RELATIONSHIP,
          target: `../pivotCache/${assignment.cache.definitionPartName.slice(assignment.cache.definitionPartName.lastIndexOf("/") + 1)}`,
        }])),
      ] as const,
    ]),
    ...noteAssignments.flatMap((assignment) => {
      const sheetIndex = noteAssignmentsBySheet.indexOf(assignment);
      const notes = workbook.sheets[sheetIndex]?.notes ?? [];
      return [
        [assignment.commentsPartName, writeSpreadsheetMlComments(notes)] as const,
        [assignment.vmlPartName, writeLegacyNoteVml(notes)] as const,
      ];
    }),
    ...threadedCommentAssignments.map((assignment) => {
      const sheetIndex = threadedCommentAssignmentsBySheet.indexOf(assignment);
      return [
        assignment.partName,
        writeSpreadsheetMlThreadedComments(
          workbook.sheets[sheetIndex]?.threadedComments ?? [],
          workbook.commentPersons ?? [],
        ),
      ] as const;
    }),
    ...drawingAssignments.flatMap((assignment) => [
      [
        assignment.partName,
        writeSpreadsheetMlDrawing(
          assignment.objects.map((object) => object.kind === "chart"
            ? {
                kind: "chart" as const,
                record: object.assignment.chart,
                relationshipId: object.assignment.relationshipId,
              }
            : {
                kind: "image" as const,
                record: object.assignment.image,
                relationshipId: object.assignment.relationshipId,
              }),
        ),
      ] as const,
      [
        relationshipPartNameForSource(assignment.partName),
        writeRelationships(createRelationshipSet(
          assignment.partName,
          assignment.objects.map((object) => object.kind === "chart"
            ? {
                id: object.assignment.relationshipId,
                type: CHART_RELATIONSHIP,
                target: `../charts/${object.assignment.partName.slice(object.assignment.partName.lastIndexOf("/") + 1)}`,
              }
            : {
                id: object.assignment.relationshipId,
                type: IMAGE_RELATIONSHIP,
                target: `../media/${object.assignment.partName.slice(object.assignment.partName.lastIndexOf("/") + 1)}`,
              }),
        )),
      ] as const,
    ]),
    ...chartAssignments.map((assignment) => (
      [
        assignment.partName,
        writeSpreadsheetMlChart(
          assignment.chart,
          workbook,
          assignment.chartIndex,
        ),
      ] as const
    )),
    ...imageAssignments.map((assignment) => (
      [assignment.partName, assignment.image.data.slice()] as const
    )),
    ...(hasThreadedComments
      ? [[
          "xl/persons/person.xml",
          writeSpreadsheetMlCommentPersons(workbook.commentPersons ?? []),
        ] as const]
      : []),
    ...(hasSharedStrings
      ? [["xl/sharedStrings.xml", writeSharedStrings(sharedStrings)] as const]
      : []),
    ["xl/styles.xml", writeSpreadsheetMlStyles(
      workbook.styles,
      workbook.differentialStyles ?? [],
      workbook.customColors ?? [],
      workbook.defaultFontColor ?? "#000000",
      workbook.customTableStyles ?? [],
    )],
    ["xl/theme/theme1.xml", writeSpreadsheetMlTheme(workbook.colorTheme)],
    ...(hasDynamicArrays
      ? [["xl/metadata.xml", writeDynamicArrayMetadata()] as const]
      : []),
  ];
  const sheetByPart = new Map<string, string>();
  workbook.sheets.forEach((sheet, index) => {
    sheetByPart.set(`xl/worksheets/sheet${index + 1}.xml`, sheet.name);
    for (const table of tableAssignmentsBySheet[index] ?? []) sheetByPart.set(table.partName, sheet.name);
    const note = noteAssignmentsBySheet[index];
    if (note) {sheetByPart.set(note.commentsPartName, sheet.name); sheetByPart.set(note.vmlPartName, sheet.name);}
    const threaded = threadedCommentAssignmentsBySheet[index];
    if (threaded) sheetByPart.set(threaded.partName, sheet.name);
    const drawing = drawingAssignmentsBySheet[index];
    if (drawing) {
      sheetByPart.set(drawing.partName, sheet.name);
      for (const chart of drawing.charts) sheetByPart.set(chart.partName, sheet.name);
    }
    for (const pivot of pivotTableAssignmentsBySheet[index] ?? []) sheetByPart.set(pivot.partName, sheet.name);
  });
  for (const [partName, bytes] of parts) {
    for (const kind of xstringUnsupportedFields(bytes)) reportField(kind, sheetByPart.get(partName));
  }
  const pkg = createOoxmlPackage(parts);
  readOoxmlPackageGraph(pkg);
  return pkg;
}
