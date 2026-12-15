import type {SpreadsheetMlNumberFormat} from "./spreadsheetml-styles";
import {readXstringAttribute} from "./spreadsheetml-xstring";
import {tokenizeXml} from "./spreadsheetml-xml";
import { labelToCoord } from "./spreadsheet-primitives";
import {
  type XmlStartElementToken,
} from "@msheet/ooxml";
import type {
  XlsxCoreCellValue,
  XlsxCoreMergeRecord,
  XlsxCorePivotCacheFieldGroupRecord,
  XlsxCorePivotCacheRecord,
  XlsxCorePivotDataFieldRecord,
  XlsxCorePivotFilterRecord,
  XlsxCorePivotTableRecord,
} from "./xlsx-core-records";
import {
  XlsxWorkbookFormatError,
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
const MAX_PIVOT_FIELDS = 16_384;
const MAX_PIVOT_SHARED_ITEMS = 1_000_000;
const MAX_PIVOT_RECORDS = 1_048_576;
const MAX_UNSIGNED_INT = 4_294_967_295;

interface ElementFrame {
  localName: string;
  namespaceUri: string | null;
}

interface MutableCacheField {
  name: string;
  databaseField: boolean;
  sharedItems: Array<{ value?: XlsxCoreCellValue }>;
  sharedItemsCount?: number;
  sharedItemsSeen: boolean;
  grouping?: {
    baseFieldIndex?: number;
    parentFieldIndex?: number;
    range?: XlsxCorePivotCacheFieldGroupRecord["range"];
    rangeSeen: boolean;
    discreteItemIndexes?: number[];
    discreteItemsCount?: number;
    discreteSeen: boolean;
    groupItems: Array<{ value?: XlsxCoreCellValue }>;
    groupItemsCount?: number;
    groupItemsSeen: boolean;
  };
}

interface MutablePivotItem {
  sharedItemIndex?: number;
  hidden: boolean;
  type?: string;
}

interface MutablePivotField {
  defaultSubtotal: boolean;
  items: MutablePivotItem[];
  itemsCount?: number;
  itemsSeen: boolean;
  showAll: boolean;
  sortType?: "ascending" | "descending";
  autoSortScopeSeen: boolean;
  autoSortMeasureIndexes: number[];
}

interface MutableAdvancedPivotFilter {
  fieldIndex: number;
  type: string;
  measureIndex?: number;
  stringValue1?: string;
  customValues: string[];
  top10?: {
    top: boolean;
    percent: boolean;
    value: number;
  };
}

const LABEL_FILTER_OPERATORS: Readonly<Record<
  string,
  Extract<XlsxCorePivotFilterRecord, { kind: "label" }>["operator"]
>> = {
  captionEqual: "equals",
  captionNotEqual: "notEquals",
  captionBeginsWith: "beginsWith",
  captionEndsWith: "endsWith",
  captionContains: "contains",
  captionNotContains: "doesNotContain",
};

const VALUE_FILTER_OPERATORS: Readonly<Record<
  string,
  Extract<XlsxCorePivotFilterRecord, { kind: "value" }>["operator"]
>> = {
  valueEqual: "equals",
  valueNotEqual: "notEquals",
  valueGreaterThan: "greaterThan",
  valueGreaterThanOrEqual: "greaterThanOrEqual",
  valueLessThan: "lessThan",
  valueLessThanOrEqual: "lessThanOrEqual",
  valueBetween: "between",
  valueNotBetween: "notBetween",
};

export interface SpreadsheetMlPivotWarningSink {
  add(code: XlsxCompatibilityWarningCode, message: string, sheetName?: string): void;
}

export interface ParsedSpreadsheetMlPivotCache extends XlsxCorePivotCacheRecord {
  readonly recordsRelationshipId?: string;
  readonly declaredRecordCount?: number;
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

function isParent(frame: ElementFrame | undefined, localName: string): boolean {
  return frame?.localName === localName && isSpreadsheetMlNamespace(frame.namespaceUri);
}

function attribute(token: XmlStartElementToken, localName: string): string | undefined {
  return readXstringAttribute(token, localName);
}

function relationshipAttribute(token: XmlStartElementToken, localName: string): string | undefined {
  return token.attributes.find((candidate) => (
    candidate.name.localName === localName
    && isDocumentRelationshipsNamespace(candidate.name.namespaceUri)
  ))?.value;
}

function parseBoolean(value: string | undefined, fallback: boolean): boolean {
  if (value === undefined) return fallback;
  if (value === "1" || value === "true") return true;
  if (value === "0" || value === "false") return false;
  return invalidFile(`A PivotTable boolean is invalid: ${JSON.stringify(value)}.`);
}

function parseInteger(
  value: string | undefined,
  label: string,
  options: { minimum?: number; maximum?: number; required?: boolean } = {},
): number | undefined {
  if (value === undefined) {
    if (options.required) invalidFile(`${label} is missing.`);
    return undefined;
  }
  if (!/^-?\d+$/.test(value)) invalidFile(`${label} is invalid.`);
  const parsed = Number(value);
  if (
    !Number.isSafeInteger(parsed)
    || (options.minimum !== undefined && parsed < options.minimum)
    || (options.maximum !== undefined && parsed > options.maximum)
  ) invalidFile(`${label} is invalid.`);
  return parsed;
}

function parseFiniteNumber(value: string | undefined, label: string): number | undefined {
  if (value === undefined) return undefined;
  const parsed = Number(value);
  if (!Number.isFinite(parsed)) invalidFile(`${label} is invalid.`);
  return parsed;
}

function finishAdvancedPivotFilter(
  filter: MutableAdvancedPivotFilter,
): Exclude<XlsxCorePivotFilterRecord, { kind: "report" | "axis" }> | undefined {
  const labelOperator = LABEL_FILTER_OPERATORS[filter.type];
  if (labelOperator) {
    if (filter.stringValue1 === undefined) {
      invalidFile("A PivotTable label filter is missing its comparison value.");
    }
    return {
      kind: "label",
      fieldIndex: filter.fieldIndex,
      operator: labelOperator,
      value: filter.stringValue1,
    };
  }
  const valueOperator = VALUE_FILTER_OPERATORS[filter.type];
  if (valueOperator) {
    if (filter.measureIndex === undefined) {
      invalidFile("A PivotTable value filter is missing its measure field.");
    }
    const expectedValues = valueOperator === "between" || valueOperator === "notBetween" ? 2 : 1;
    if (filter.customValues.length !== expectedValues) {
      invalidFile("A PivotTable value filter has invalid comparison criteria.");
    }
    const values = filter.customValues.map((value) => (
      parseFiniteNumber(value, "A PivotTable value-filter comparison")!
    ));
    return {
      kind: "value",
      fieldIndex: filter.fieldIndex,
      measureIndex: filter.measureIndex,
      operator: valueOperator,
      value: values[0]!,
      ...(values[1] !== undefined ? { secondValue: values[1] } : {}),
    };
  }
  if (filter.type === "count") {
    if (filter.measureIndex === undefined || !filter.top10 || filter.top10.percent) {
      invalidFile("A PivotTable rank filter has invalid criteria.");
    }
    if (!Number.isSafeInteger(filter.top10.value) || filter.top10.value <= 0) {
      invalidFile("A PivotTable rank-filter count is invalid.");
    }
    return {
      kind: "rank",
      fieldIndex: filter.fieldIndex,
      measureIndex: filter.measureIndex,
      direction: filter.top10.top ? "top" : "bottom",
      count: filter.top10.value,
    };
  }
  return undefined;
}

function parseDateTime(value: string | undefined, label: string): string | undefined {
  if (value === undefined) return undefined;
  if (!Number.isFinite(Date.parse(value))) invalidFile(`${label} is invalid.`);
  return value;
}

function parseRange(value: string | undefined, label: string): XlsxCoreMergeRecord {
  if (!value) invalidFile(`${label} is missing.`);
  const [startText, endText = startText, extra] = value.replace(/\$/g, "").split(":");
  if (extra || !startText || !endText) invalidFile(`${label} is invalid.`);
  const start = labelToCoord(startText);
  const end = labelToCoord(endText);
  if (
    !start
    || !end
    || start.row < 0
    || start.col < 0
    || end.row < start.row
    || end.col < start.col
    || end.row >= MAX_XLSX_ROWS
    || end.col >= MAX_XLSX_COLUMNS
  ) invalidFile(`${label} is invalid.`);
  return { start, end };
}

function parseSharedItem(token: XmlStartElementToken): { value?: XlsxCoreCellValue } {
  const raw = attribute(token, "v");
  switch (token.name.localName) {
    case "m":
      return {};
    case "s":
      if (raw === undefined) invalidFile("A PivotCache string item is missing its value.");
      return { value: { kind: "string", value: raw } };
    case "n": {
      if (raw === undefined || !Number.isFinite(Number(raw))) {
        invalidFile("A PivotCache numeric item is invalid.");
      }
      return { value: { kind: "number", value: Number(raw) } };
    }
    case "b":
      if (raw === undefined) invalidFile("A PivotCache boolean item is missing its value.");
      return { value: { kind: "boolean", value: parseBoolean(raw, false) } };
    case "d":
      if (raw === undefined || !Number.isFinite(Date.parse(raw))) {
        invalidFile("A PivotCache date item is invalid.");
      }
      return { value: { kind: "date", value: raw } };
    case "e":
      if (!raw) invalidFile("A PivotCache error item is missing its value.");
      return { value: { kind: "error", value: raw } };
    default:
      return invalidFile("A PivotCache shared item has an unsupported value type.");
  }
}

export function parseSpreadsheetMlPivotCacheDefinition(
  bytes: Uint8Array,
  cacheId: number,
  sheetNames: readonly string[],
  warnings: SpreadsheetMlPivotWarningSink,
): ParsedSpreadsheetMlPivotCache {
  const stack: ElementFrame[] = [];
  const fields: MutableCacheField[] = [];
  let rootSeen = false;
  let cacheSourceSeen = false;
  let worksheetSourceSeen = false;
  let cacheSourceType: string | undefined;
  let cacheFieldsSeen = false;
  let cacheFieldsCount: number | undefined;
  let currentField: MutableCacheField | null = null;
  let source: XlsxCorePivotCacheRecord["source"];
  let recordsRelationshipId: string | undefined;
  let declaredRecordCount: number | undefined;
  let refreshOnLoad = false;
  let sharedItemCount = 0;
  let unsupportedSourceSemantics = false;

  for (const token of tokenizeXml(bytes)) {
    if (token.type === "end-element") {
      const ended = stack.pop();
      if (currentField && isParent(ended, "cacheField")) {
        if (
          currentField.sharedItemsCount !== undefined
          && currentField.sharedItemsCount !== currentField.sharedItems.length
        ) invalidFile("A PivotCache shared-items count does not match its children.");
        if (currentField.grouping) {
          const grouping = currentField.grouping;
          if (
            grouping.discreteItemsCount !== undefined
            && grouping.discreteItemsCount !== grouping.discreteItemIndexes?.length
          ) invalidFile("A PivotCache discrete-grouping count does not match its children.");
          if (
            grouping.groupItemsCount !== undefined
            && grouping.groupItemsCount !== grouping.groupItems.length
          ) invalidFile("A PivotCache group-items count does not match its children.");
        }
        if (fields.length >= MAX_PIVOT_FIELDS) invalidFile("PivotCache fields exceed the supported limit.");
        fields.push(currentField);
        currentField = null;
      }
      continue;
    }
    if (token.type !== "start-element") continue;
    const parent = stack[stack.length - 1];
    if (stack.length === 0) {
      if (
        rootSeen
        || token.name.localName !== "pivotCacheDefinition"
        || !isSpreadsheetMlNamespace(token.name.namespaceUri)
      ) invalidFile("A PivotCache definition part has an invalid root element.");
      rootSeen = true;
      recordsRelationshipId = relationshipAttribute(token, "id");
      declaredRecordCount = parseInteger(
        attribute(token, "recordCount"),
        "A PivotCache record count",
        { minimum: 0, maximum: MAX_PIVOT_RECORDS },
      );
      refreshOnLoad = parseBoolean(attribute(token, "refreshOnLoad"), false);
      if (
        parseBoolean(attribute(token, "invalid"), false)
        || parseBoolean(attribute(token, "upgradeOnRefresh"), false)
      ) refreshOnLoad = true;
    } else if (isSpreadsheetMlNamespace(token.name.namespaceUri)) {
      const localName = token.name.localName;
      if (localName === "cacheSource" && isParent(parent, "pivotCacheDefinition")) {
        if (cacheSourceSeen) invalidFile("A PivotCache contains duplicate cache sources.");
        cacheSourceSeen = true;
        cacheSourceType = attribute(token, "type");
        if (!cacheSourceType) invalidFile("A PivotCache source is missing its type.");
        if (cacheSourceType !== "worksheet") {
          warnings.add(
            "pivot-tables",
            "External, consolidation, and scenario PivotCache sources are not imported.",
          );
        }
      } else if (localName === "worksheetSource" && isParent(parent, "cacheSource")) {
        if (worksheetSourceSeen) invalidFile("A PivotCache contains duplicate worksheet sources.");
        worksheetSourceSeen = true;
        if (cacheSourceType === "worksheet") {
          const reference = attribute(token, "ref");
          const sheetName = attribute(token, "sheet");
          const sourceName = attribute(token, "name");
          if (sourceName && (reference || sheetName)) {
            invalidFile("A PivotCache worksheet source mixes named and range references.");
          }
          if (sourceName) {
            source = { kind: "table", tableName: sourceName };
          } else {
            if (!reference || !sheetName) {
              invalidFile("A PivotCache range source is missing its sheet or reference.");
            }
            const sheetIndex = sheetNames.findIndex((candidate) => (
              candidate.normalize("NFC").toLowerCase()
              === sheetName.normalize("NFC").toLowerCase()
            ));
            if (sheetIndex < 0) invalidFile("A PivotCache source targets a missing worksheet.");
            source = {
              kind: "range",
              sheetIndex,
              range: parseRange(reference, "A PivotCache source range"),
            };
          }
        }
      } else if (localName === "cacheFields" && isParent(parent, "pivotCacheDefinition")) {
        if (cacheFieldsSeen) invalidFile("A PivotCache contains duplicate field collections.");
        cacheFieldsSeen = true;
        cacheFieldsCount = parseInteger(attribute(token, "count"), "A PivotCache field count", {
          minimum: 1,
          maximum: MAX_PIVOT_FIELDS,
        });
      } else if (localName === "cacheField" && isParent(parent, "cacheFields")) {
        if (currentField) invalidFile("PivotCache fields cannot be nested.");
        const fieldName = attribute(token, "name");
        if (!fieldName) invalidFile("A PivotCache field is missing its name.");
        currentField = {
          name: fieldName,
          databaseField: parseBoolean(attribute(token, "databaseField"), true),
          sharedItems: [],
          sharedItemsSeen: false,
        };
      } else if (currentField && localName === "sharedItems" && isParent(parent, "cacheField")) {
        if (currentField.sharedItemsSeen) {
          invalidFile("A PivotCache field contains duplicate shared-items collections.");
        }
        currentField.sharedItemsSeen = true;
        currentField.sharedItemsCount = parseInteger(
          attribute(token, "count"),
          "A PivotCache shared-items count",
          { minimum: 0, maximum: MAX_PIVOT_SHARED_ITEMS },
        );
      } else if (
        currentField
        && isParent(parent, "sharedItems")
        && (localName === "m" || localName === "s" || localName === "n" || localName === "b" || localName === "d" || localName === "e")
      ) {
        sharedItemCount += 1;
        if (sharedItemCount > MAX_PIVOT_SHARED_ITEMS) {
          throw new XlsxWorkbookFormatError(
            "file-too-large",
            "PivotCache shared items exceed the supported limit.",
          );
        }
        currentField.sharedItems.push(parseSharedItem(token));
      } else if (currentField && localName === "fieldGroup" && isParent(parent, "cacheField")) {
        if (currentField.grouping) {
          invalidFile("A PivotCache field contains duplicate grouping properties.");
        }
        currentField.grouping = {
          baseFieldIndex: parseInteger(attribute(token, "base"), "A PivotCache grouping base field", {
            minimum: 0,
            maximum: MAX_PIVOT_FIELDS - 1,
          }),
          parentFieldIndex: parseInteger(attribute(token, "par"), "A PivotCache grouping parent field", {
            minimum: 0,
            maximum: MAX_PIVOT_FIELDS - 1,
          }),
          rangeSeen: false,
          discreteSeen: false,
          groupItems: [],
          groupItemsSeen: false,
        };
      } else if (
        currentField?.grouping
        && localName === "rangePr"
        && isParent(parent, "fieldGroup")
      ) {
        const grouping = currentField.grouping;
        if (grouping.rangeSeen || grouping.discreteSeen) {
          invalidFile("A PivotCache field contains incompatible or duplicate grouping properties.");
        }
        grouping.rangeSeen = true;
        const groupBy = attribute(token, "groupBy") ?? "range";
        if (
          groupBy !== "range"
          && groupBy !== "days"
          && groupBy !== "months"
          && groupBy !== "quarters"
          && groupBy !== "years"
        ) {
          unsupportedSourceSemantics = true;
          warnings.add(
            "pivot-tables",
            "Second, minute, and hour PivotTable date groupings are not imported.",
          );
        } else {
          const startNumber = parseFiniteNumber(
            attribute(token, "startNum"),
            "A PivotCache grouping start number",
          );
          const endNumber = parseFiniteNumber(
            attribute(token, "endNum"),
            "A PivotCache grouping end number",
          );
          const startDate = parseDateTime(
            attribute(token, "startDate"),
            "A PivotCache grouping start date",
          );
          const endDate = parseDateTime(
            attribute(token, "endDate"),
            "A PivotCache grouping end date",
          );
          const interval = parseFiniteNumber(
            attribute(token, "groupInterval"),
            "A PivotCache grouping interval",
          );
          grouping.range = {
            groupBy,
            autoStart: parseBoolean(attribute(token, "autoStart"), true),
            autoEnd: parseBoolean(attribute(token, "autoEnd"), true),
            ...(startNumber !== undefined ? { startNumber } : {}),
            ...(endNumber !== undefined ? { endNumber } : {}),
            ...(startDate !== undefined ? { startDate } : {}),
            ...(endDate !== undefined ? { endDate } : {}),
            ...(interval !== undefined ? { interval } : {}),
          };
        }
      } else if (
        currentField?.grouping
        && localName === "discretePr"
        && isParent(parent, "fieldGroup")
      ) {
        const grouping = currentField.grouping;
        if (grouping.discreteSeen || grouping.rangeSeen) {
          invalidFile("A PivotCache field contains incompatible or duplicate grouping properties.");
        }
        grouping.discreteSeen = true;
        grouping.discreteItemsCount = parseInteger(
          attribute(token, "count"),
          "A PivotCache discrete-grouping count",
          { minimum: 0, maximum: MAX_PIVOT_SHARED_ITEMS },
        );
        grouping.discreteItemIndexes = [];
      } else if (
        currentField?.grouping?.discreteItemIndexes
        && localName === "x"
        && isParent(parent, "discretePr")
      ) {
        if (currentField.grouping.discreteItemIndexes.length >= MAX_PIVOT_SHARED_ITEMS) invalidFile("PivotCache grouping items exceed the supported limit.");
        currentField.grouping.discreteItemIndexes.push(parseInteger(
          attribute(token, "v"),
          "A PivotCache discrete-grouping item index",
          { minimum: 0, maximum: MAX_PIVOT_SHARED_ITEMS - 1, required: true },
        )!);
      } else if (
        currentField?.grouping
        && localName === "groupItems"
        && isParent(parent, "fieldGroup")
      ) {
        const grouping = currentField.grouping;
        if (grouping.groupItemsSeen) {
          invalidFile("A PivotCache field contains duplicate group-item collections.");
        }
        grouping.groupItemsSeen = true;
        grouping.groupItemsCount = parseInteger(
          attribute(token, "count"),
          "A PivotCache group-items count",
          { minimum: 0, maximum: MAX_PIVOT_SHARED_ITEMS },
        );
      } else if (
        currentField?.grouping
        && isParent(parent, "groupItems")
        && (localName === "m" || localName === "s" || localName === "n" || localName === "b" || localName === "d" || localName === "e")
      ) {
        sharedItemCount += 1;
        if (sharedItemCount > MAX_PIVOT_SHARED_ITEMS) {
          throw new XlsxWorkbookFormatError(
            "file-too-large",
            "PivotCache shared and grouped items exceed the supported limit.",
          );
        }
        currentField.grouping.groupItems.push(parseSharedItem(token));
      } else if (
        localName === "calculatedItems"
        || localName === "calculatedMembers"
        || localName === "cacheHierarchies"
        || localName === "tupleCache"
      ) {
        unsupportedSourceSemantics = true;
        warnings.add(
          "pivot-tables",
          "Calculated and OLAP PivotCache metadata is not imported.",
        );
      }
    }
    stack.push({ localName: token.name.localName, namespaceUri: token.name.namespaceUri });
  }

  if (!rootSeen || !cacheSourceSeen || !cacheFieldsSeen) {
    invalidFile("A PivotCache definition part is incomplete.");
  }
  if (cacheFieldsCount !== undefined && cacheFieldsCount !== fields.length) {
    invalidFile("A PivotCache field count does not match its children.");
  }
  let generatedFieldSeen = false;
  fields.forEach((field, fieldIndex) => {
    if (!field.databaseField) generatedFieldSeen = true;
    else if (generatedFieldSeen) {
      invalidFile("PivotCache source fields must precede application-created fields.");
    }
    const grouping = field.grouping;
    if (!grouping) return;
    for (const [label, index] of [
      ["base", grouping.baseFieldIndex],
      ["parent", grouping.parentFieldIndex],
    ] as const) {
      if (index !== undefined && !fields[index]) {
        invalidFile(`A PivotCache grouping ${label} field is missing.`);
      }
    }
    if (
      (grouping.rangeSeen || grouping.discreteSeen || grouping.groupItemsSeen)
      && grouping.baseFieldIndex === undefined
    ) invalidFile("A PivotCache grouping is missing its base field.");
    if (grouping.rangeSeen && !grouping.range) return;
    if (grouping.range) {
      const range = grouping.range;
      if (!grouping.groupItemsSeen || grouping.groupItems.length === 0) {
        invalidFile("A PivotCache range grouping is missing its group items.");
      }
      if (range.interval !== undefined && range.interval <= 0) {
        invalidFile("A PivotCache grouping interval must be positive.");
      }
      if (range.groupBy === "range") {
        if (
          range.startNumber === undefined
          || range.endNumber === undefined
          || range.interval === undefined
          || range.startNumber >= range.endNumber
        ) invalidFile("A PivotCache numeric grouping range is incomplete.");
      } else if (
        !range.autoStart
        || !range.autoEnd
        || (range.groupBy === "days" && (range.interval ?? 1) !== 1)
      ) {
        unsupportedSourceSemantics = true;
        warnings.add(
          "pivot-tables",
          "Explicit date bounds and multi-day PivotTable group intervals are not imported.",
        );
      }
    }
    if (grouping.discreteSeen) {
      const baseIndex = grouping.baseFieldIndex!;
      const baseItems = fields[baseIndex]!.sharedItems;
      const indexes = grouping.discreteItemIndexes ?? [];
      if (!grouping.groupItemsSeen || indexes.length !== baseItems.length) {
        invalidFile("A PivotCache manual grouping does not map every base item.");
      }
      if (indexes.some((index) => !grouping.groupItems[index])) {
        invalidFile("A PivotCache manual grouping references a missing group item.");
      }
    }
    if (!field.databaseField && grouping.baseFieldIndex === fieldIndex) {
      invalidFile("An application-created PivotCache field cannot group itself.");
    }
  });
  return {
    cacheId,
    ...(source && !unsupportedSourceSemantics ? { source } : {}),
    fields: fields.map((field) => ({
      name: field.name,
      ...(!field.databaseField ? { databaseField: false } : {}),
      sharedItems: field.sharedItems,
      ...(field.grouping
        ? {
            grouping: {
              ...(field.grouping.baseFieldIndex !== undefined
                ? { baseFieldIndex: field.grouping.baseFieldIndex }
                : {}),
              ...(field.grouping.parentFieldIndex !== undefined
                ? { parentFieldIndex: field.grouping.parentFieldIndex }
                : {}),
              ...(field.grouping.range ? { range: field.grouping.range } : {}),
              ...(field.grouping.discreteItemIndexes
                ? { discreteItemIndexes: field.grouping.discreteItemIndexes }
                : {}),
              groupItems: field.grouping.groupItems,
            },
          }
        : {}),
    })),
    refreshOnLoad,
    ...(recordsRelationshipId ? { recordsRelationshipId } : {}),
    ...(declaredRecordCount !== undefined ? { declaredRecordCount } : {}),
  };
}

export function parseSpreadsheetMlPivotCacheRecords(
  bytes: Uint8Array,
  cache: XlsxCorePivotCacheRecord,
): NonNullable<XlsxCorePivotCacheRecord["records"]> {
  const recordFields = cache.fields.filter((field) => field.databaseField !== false);
  const stack: ElementFrame[] = [];
  let rootSeen = false;
  let declaredCount: number | undefined;
  let count = 0;
  const records: Array<Array<XlsxCoreCellValue | undefined>> = [];
  let record: Array<XlsxCoreCellValue | undefined> = [];
  let currentRecordValueCount: number | null = null;
  for (const token of tokenizeXml(bytes)) {
    if (token.type === "end-element") {
      const ended = stack.pop();
      if (isParent(ended, "r")) {
        if (currentRecordValueCount !== recordFields.length) {
          invalidFile("A PivotCache record does not match its cache-field count.");
        }
        records.push(record);
        currentRecordValueCount = null;
      }
      continue;
    }
    if (token.type !== "start-element") continue;
    const parent = stack[stack.length - 1];
    if (stack.length === 0) {
      if (
        rootSeen
        || token.name.localName !== "pivotCacheRecords"
        || !isSpreadsheetMlNamespace(token.name.namespaceUri)
      ) invalidFile("A PivotCache records part has an invalid root element.");
      rootSeen = true;
      declaredCount = parseInteger(attribute(token, "count"), "A PivotCache records count", {
        minimum: 0,
        maximum: MAX_PIVOT_RECORDS,
      });
    } else if (token.name.localName === "r" && isParent(parent, "pivotCacheRecords")) {
      if (currentRecordValueCount !== null) invalidFile("PivotCache records cannot be nested.");
      currentRecordValueCount = 0;
      record = [];
      count += 1;
      if (count > MAX_PIVOT_RECORDS) {
        throw new XlsxWorkbookFormatError("file-too-large", "A PivotCache contains too many records.");
      }
    } else if (currentRecordValueCount !== null && isParent(parent, "r")) {
      const localName = token.name.localName;
      if (!isSpreadsheetMlNamespace(token.name.namespaceUri)) {
        invalidFile("A PivotCache record contains a foreign value element.");
      }
      const raw = attribute(token, "v");
      if (localName === "x") {
        const field = recordFields[currentRecordValueCount];
        const sharedItemIndex = parseInteger(raw, "A PivotCache record shared-item index", {
          minimum: 0,
          maximum: MAX_PIVOT_SHARED_ITEMS - 1,
          required: true,
        })!;
        if (!field || !field.sharedItems[sharedItemIndex]) {
          invalidFile("A PivotCache record references a missing shared item.");
        }
        record.push(field.sharedItems[sharedItemIndex].value);
      } else {
        record.push(parseSharedItem(token).value);
      }
      currentRecordValueCount += 1;
      if (currentRecordValueCount > recordFields.length) {
        invalidFile("A PivotCache record contains too many field values.");
      }
    }
    stack.push({ localName: token.name.localName, namespaceUri: token.name.namespaceUri });
  }
  if (!rootSeen || declaredCount !== undefined && declaredCount !== count) {
    invalidFile("A PivotCache records count does not match its record children.");
  }
  return records;
}

const PIVOT_AGGREGATIONS: Readonly<Record<string, XlsxCorePivotDataFieldRecord["aggregation"]>> = {
  sum: "sum",
  count: "count",
  countNums: "countNumbers",
  average: "average",
  min: "min",
  max: "max",
};

const PIVOT_VALUE_CALCULATIONS: Readonly<Record<string, NonNullable<XlsxCorePivotDataFieldRecord["valueCalculation"]>>> = {
  normal: "normal",
  percentOfTotal: "percentOfGrandTotal",
  percentOfRow: "percentOfRowTotal",
  percentOfCol: "percentOfColumnTotal",
};

function pivotStyleId(name: string | undefined): XlsxCorePivotTableRecord["style"]["styleId"] {
  if (!name) return "none";
  if (name === "PivotStyleLight16") return "lightGreen";
  return name.startsWith("PivotStyleMedium") ? "mediumGreen" : "lightGreen";
}

export function parseSpreadsheetMlPivotTableDefinition(
  bytes: Uint8Array,
  numberFormats: ReadonlyMap<number, SpreadsheetMlNumberFormat>,
  warnings: SpreadsheetMlPivotWarningSink,
  sheetName: string,
  customStyleNames: readonly string[] = [],
): XlsxCorePivotTableRecord {
  const stack: ElementFrame[] = [];
  const pivotFields: MutablePivotField[] = [];
  const rowFieldIndexes: number[] = [];
  const columnFieldIndexes: number[] = [];
  const pageFields: Array<{ fieldIndex: number; itemIndex?: number }> = [];
  const dataFields: XlsxCorePivotDataFieldRecord[] = [];
  let rootSeen = false;
  let name = "";
  let cacheId: number | undefined;
  let location: XlsxCoreMergeRecord | undefined;
  let pivotFieldsCount: number | undefined;
  const collectionsSeen = new Set<string>();
  let rowFieldsCount: number | undefined;
  let columnFieldsCount: number | undefined;
  let pageFieldsCount: number | undefined;
  let dataFieldsCount: number | undefined;
  let filtersCount: number | undefined;
  let advancedFilterChildCount = 0;
  let rowFieldChildCount = 0;
  let columnFieldChildCount = 0;
  let dataFieldChildCount = 0;
  let currentPivotField: MutablePivotField | null = null;
  let currentAdvancedFilter: MutableAdvancedPivotFilter | null = null;
  let currentAutoSortReferenceField: number | undefined;
  const advancedFilters: Array<Exclude<
    XlsxCorePivotFilterRecord,
    { kind: "report" | "axis" }
  >> = [];
  let rowGrandTotals = true;
  let columnGrandTotals = true;
  let reportLayout: XlsxCorePivotTableRecord["reportLayout"] = "compact";
  let style: XlsxCorePivotTableRecord["style"] = {
    styleId: "none",
    showRowHeaders: true,
    showColumnHeaders: true,
    bandedRows: false,
    bandedColumns: false,
  };
  let unsupportedSemantics = false;

  for (const token of tokenizeXml(bytes)) {
    if (token.type === "end-element") {
      const ended = stack.pop();
      if (isParent(ended, "reference")) currentAutoSortReferenceField = undefined;
      if (currentAdvancedFilter && isParent(ended, "filter")) {
        const filter = finishAdvancedPivotFilter(currentAdvancedFilter);
        if (filter) advancedFilters.push(filter);
        currentAdvancedFilter = null;
      }
      if (currentPivotField && isParent(ended, "pivotField")) {
        if (
          currentPivotField.itemsCount !== undefined
          && currentPivotField.itemsCount !== currentPivotField.items.length
        ) invalidFile("A PivotTable field-items count does not match its children.");
        if (pivotFields.length >= MAX_PIVOT_FIELDS) invalidFile("PivotTable fields exceed the supported limit.");
        pivotFields.push(currentPivotField);
        currentPivotField = null;
      }
      continue;
    }
    if (token.type !== "start-element") continue;
    const parent = stack[stack.length - 1];
    if (stack.length === 0) {
      if (
        rootSeen
        || token.name.localName !== "pivotTableDefinition"
        || !isSpreadsheetMlNamespace(token.name.namespaceUri)
      ) invalidFile("A PivotTable definition part has an invalid root element.");
      rootSeen = true;
      name = attribute(token, "name") ?? "";
      if (!name || name.length > 255) invalidFile("A PivotTable has an invalid name.");
      cacheId = parseInteger(attribute(token, "cacheId"), "A PivotTable cache id", {
        minimum: 0,
        maximum: MAX_UNSIGNED_INT,
        required: true,
      });
      rowGrandTotals = parseBoolean(attribute(token, "rowGrandTotals"), true);
      columnGrandTotals = parseBoolean(attribute(token, "colGrandTotals"), true);
      reportLayout = parseBoolean(attribute(token, "compact"), true)
        ? "compact"
        : parseBoolean(attribute(token, "outline"), false) ? "outline" : "tabular";
    } else if (isSpreadsheetMlNamespace(token.name.namespaceUri)) {
      const localName = token.name.localName;
      if (localName === "location" && isParent(parent, "pivotTableDefinition")) {
        if (location) invalidFile("A PivotTable contains duplicate locations.");
        location = parseRange(attribute(token, "ref"), "A PivotTable location");
      } else if (localName === "pivotFields" && isParent(parent, "pivotTableDefinition")) {
        if (collectionsSeen.has("pivotFields")) invalidFile("A PivotTable contains duplicate field collections.");
        collectionsSeen.add("pivotFields");
        pivotFieldsCount = parseInteger(attribute(token, "count"), "A PivotTable field count", {
          minimum: 1,
          maximum: MAX_PIVOT_FIELDS,
        });
      } else if (localName === "pivotField" && isParent(parent, "pivotFields")) {
        if (currentPivotField) invalidFile("PivotTable fields cannot be nested.");
        const sortType = attribute(token, "sortType");
        if (sortType && sortType !== "manual" && sortType !== "ascending" && sortType !== "descending") {
          invalidFile("A PivotTable field sort type is invalid.");
        }
        currentPivotField = {
          defaultSubtotal: parseBoolean(attribute(token, "defaultSubtotal"), true),
          items: [],
          itemsSeen: false,
          showAll: parseBoolean(attribute(token, "showAll"), true),
          autoSortScopeSeen: false,
          autoSortMeasureIndexes: [],
          ...(sortType === "ascending" || sortType === "descending" ? { sortType } : {}),
        };
      } else if (currentPivotField && localName === "items" && isParent(parent, "pivotField")) {
        if (currentPivotField.itemsSeen) {
          invalidFile("A PivotTable field contains duplicate item collections.");
        }
        currentPivotField.itemsSeen = true;
        currentPivotField.itemsCount = parseInteger(
          attribute(token, "count"),
          "A PivotTable field-items count",
          { minimum: 0, maximum: MAX_PIVOT_SHARED_ITEMS },
        );
      } else if (currentPivotField && localName === "item" && isParent(parent, "items")) {
        if (currentPivotField.items.length >= MAX_PIVOT_SHARED_ITEMS) invalidFile("PivotTable items exceed the supported limit.");
        currentPivotField.items.push({
          ...(attribute(token, "x") !== undefined
            ? {
                sharedItemIndex: parseInteger(
                  attribute(token, "x"),
                  "A PivotTable shared-item index",
                  { minimum: 0, maximum: MAX_UNSIGNED_INT, required: true },
                ),
              }
            : {}),
          hidden: parseBoolean(attribute(token, "h"), false),
          ...(attribute(token, "t") ? { type: attribute(token, "t") } : {}),
        });
      } else if (
        currentPivotField
        && localName === "autoSortScope"
        && isParent(parent, "pivotField")
      ) {
        if (currentPivotField.autoSortScopeSeen) {
          invalidFile("A PivotTable field contains duplicate auto-sort scopes.");
        }
        currentPivotField.autoSortScopeSeen = true;
      } else if (
        currentPivotField?.autoSortScopeSeen
        && localName === "reference"
        && isParent(parent, "references")
      ) {
        currentAutoSortReferenceField = parseInteger(
          attribute(token, "field"),
          "A PivotTable auto-sort reference field",
          { minimum: 0, maximum: MAX_UNSIGNED_INT, required: true },
        );
      } else if (
        currentPivotField?.autoSortScopeSeen
        && localName === "x"
        && isParent(parent, "reference")
        && currentAutoSortReferenceField === MAX_UNSIGNED_INT - 1
      ) {
        currentPivotField.autoSortMeasureIndexes.push(parseInteger(
          attribute(token, "v"),
          "A PivotTable auto-sort measure index",
          { minimum: 0, maximum: MAX_PIVOT_FIELDS - 1, required: true },
        )!);
      } else if (localName === "rowFields" && isParent(parent, "pivotTableDefinition")) {
        if (collectionsSeen.has("rowFields")) invalidFile("A PivotTable contains duplicate row fields.");
        collectionsSeen.add("rowFields");
        rowFieldsCount = parseInteger(attribute(token, "count"), "A PivotTable row-field count", {
          minimum: 1,
          maximum: MAX_PIVOT_FIELDS,
        });
      } else if (localName === "colFields" && isParent(parent, "pivotTableDefinition")) {
        if (collectionsSeen.has("colFields")) invalidFile("A PivotTable contains duplicate column fields.");
        collectionsSeen.add("colFields");
        columnFieldsCount = parseInteger(attribute(token, "count"), "A PivotTable column-field count", {
          minimum: 1,
          maximum: MAX_PIVOT_FIELDS,
        });
      } else if (localName === "field" && (isParent(parent, "rowFields") || isParent(parent, "colFields"))) {
        if (isParent(parent, "rowFields")) rowFieldChildCount += 1;
        else columnFieldChildCount += 1;
        if (rowFieldChildCount > MAX_PIVOT_FIELDS || columnFieldChildCount > MAX_PIVOT_FIELDS) invalidFile("PivotTable axis fields exceed the supported limit.");
        const fieldIndex = parseInteger(attribute(token, "x"), "A PivotTable axis-field index", {
          minimum: -2,
          maximum: MAX_PIVOT_FIELDS - 1,
          required: true,
        })!;
        if (fieldIndex === -2) {
          if (isParent(parent, "rowFields")) {
            warnings.add(
              "pivot-tables",
              "PivotTable values placed on rows were normalized to the supported model's column-value layout.",
              sheetName,
            );
          }
        } else if (isParent(parent, "rowFields")) rowFieldIndexes.push(fieldIndex);
        else columnFieldIndexes.push(fieldIndex);
      } else if (localName === "pageFields" && isParent(parent, "pivotTableDefinition")) {
        if (collectionsSeen.has("pageFields")) invalidFile("A PivotTable contains duplicate page fields.");
        collectionsSeen.add("pageFields");
        pageFieldsCount = parseInteger(attribute(token, "count"), "A PivotTable page-field count", {
          minimum: 1,
          maximum: MAX_PIVOT_FIELDS,
        });
      } else if (localName === "pageField" && isParent(parent, "pageFields")) {
        if (pageFields.length >= MAX_PIVOT_FIELDS) invalidFile("PivotTable page fields exceed the supported limit.");
        pageFields.push({
          fieldIndex: parseInteger(attribute(token, "fld"), "A PivotTable page-field index", {
            minimum: 0,
            maximum: MAX_PIVOT_FIELDS - 1,
            required: true,
          })!,
          ...(attribute(token, "item") !== undefined
            ? {
                itemIndex: parseInteger(attribute(token, "item"), "A PivotTable page item", {
                  minimum: 0,
                  maximum: MAX_UNSIGNED_INT,
                  required: true,
                }),
              }
            : {}),
        });
      } else if (localName === "dataFields" && isParent(parent, "pivotTableDefinition")) {
        if (collectionsSeen.has("dataFields")) invalidFile("A PivotTable contains duplicate data fields.");
        collectionsSeen.add("dataFields");
        dataFieldsCount = parseInteger(attribute(token, "count"), "A PivotTable data-field count", {
          minimum: 1,
          maximum: MAX_PIVOT_FIELDS,
        });
      } else if (localName === "dataField" && isParent(parent, "dataFields")) {
        dataFieldChildCount += 1;
        if (dataFieldChildCount > MAX_PIVOT_FIELDS) invalidFile("PivotTable data fields exceed the supported limit.");
        const fieldIndex = parseInteger(attribute(token, "fld"), "A PivotTable data-field index", {
          minimum: 0,
          maximum: MAX_PIVOT_FIELDS - 1,
          required: true,
        })!;
        const subtotal = attribute(token, "subtotal") ?? "sum";
        const aggregation = PIVOT_AGGREGATIONS[subtotal];
        if (!aggregation) {
          warnings.add(
            "pivot-tables",
            "Unsupported PivotTable product, variance, and deviation measures were not imported.",
            sheetName,
          );
        } else {
          const showDataAs = attribute(token, "showDataAs") ?? "normal";
          const valueCalculation = PIVOT_VALUE_CALCULATIONS[showDataAs];
          if (!valueCalculation) {
            warnings.add(
              "pivot-tables",
              "An unsupported PivotTable Show Values As calculation was normalized to the base aggregate.",
              sheetName,
            );
          }
          const numberFormatId = parseInteger(
            attribute(token, "numFmtId"),
            "A PivotTable number-format id",
            { minimum: 0, maximum: MAX_UNSIGNED_INT },
          );
          const numberFormat = numberFormatId === undefined || numberFormatId === 0
            ? undefined
            : numberFormats.get(numberFormatId);
          const displayFormat = numberFormat?.numberFormat;
          if (numberFormatId !== undefined && numberFormatId !== 0 && !displayFormat) {
            warnings.add(
              "pivot-tables",
              "A PivotTable measure with an unknown number format uses General formatting.",
              sheetName,
            );
          }
          dataFields.push({
            fieldIndex,
            name: attribute(token, "name") || `Value ${dataFields.length + 1}`,
            aggregation,
            ...(displayFormat ? { displayFormat } : {}),
            ...(numberFormat?.numberFormatId !== undefined ? {numberFormatId: numberFormat.numberFormatId} : {}),
            ...(valueCalculation ? { valueCalculation } : { valueCalculation: "normal" }),
          });
        }
      } else if (localName === "filters" && isParent(parent, "pivotTableDefinition")) {
        if (collectionsSeen.has("filters")) {
          invalidFile("A PivotTable contains duplicate advanced-filter collections.");
        }
        collectionsSeen.add("filters");
        filtersCount = parseInteger(attribute(token, "count"), "A PivotTable filter count", {
          minimum: 0,
          maximum: MAX_PIVOT_FIELDS,
        });
      } else if (localName === "filter" && isParent(parent, "filters")) {
        if (currentAdvancedFilter) invalidFile("PivotTable filters cannot be nested.");
        advancedFilterChildCount += 1;
        if (advancedFilterChildCount > MAX_PIVOT_FIELDS) invalidFile("PivotTable filters exceed the supported limit.");
        const type = attribute(token, "type") ?? "unknown";
        currentAdvancedFilter = {
          fieldIndex: parseInteger(attribute(token, "fld"), "A PivotTable filter field", {
            minimum: 0,
            maximum: MAX_PIVOT_FIELDS - 1,
            required: true,
          })!,
          type,
          ...(attribute(token, "iMeasureFld") !== undefined
            ? {
                measureIndex: parseInteger(
                  attribute(token, "iMeasureFld"),
                  "A PivotTable filter measure index",
                  { minimum: 0, maximum: MAX_PIVOT_FIELDS - 1, required: true },
                ),
              }
            : {}),
          ...(attribute(token, "stringValue1") !== undefined
            ? { stringValue1: attribute(token, "stringValue1") }
            : {}),
          customValues: [],
        };
        parseInteger(attribute(token, "id"), "A PivotTable filter id", {
          minimum: 0,
          maximum: MAX_UNSIGNED_INT,
          required: true,
        });
        if (
          !LABEL_FILTER_OPERATORS[type]
          && !VALUE_FILTER_OPERATORS[type]
          && type !== "count"
        ) {
          unsupportedSemantics = true;
          warnings.add(
            "pivot-tables",
            `PivotTable filter type ${JSON.stringify(type)} is not imported yet.`,
            sheetName,
          );
        }
      } else if (
        currentAdvancedFilter
        && localName === "customFilter"
        && isParent(parent, "customFilters")
      ) {
        const value = attribute(token, "val");
        if (value === undefined) invalidFile("A PivotTable custom filter is missing its value.");
        currentAdvancedFilter.customValues.push(value);
      } else if (
        currentAdvancedFilter
        && localName === "top10"
        && isParent(parent, "filterColumn")
      ) {
        if (currentAdvancedFilter.top10) {
          invalidFile("A PivotTable rank filter contains duplicate criteria.");
        }
        currentAdvancedFilter.top10 = {
          top: parseBoolean(attribute(token, "top"), true),
          percent: parseBoolean(attribute(token, "percent"), false),
          value: parseFiniteNumber(attribute(token, "val"), "A PivotTable rank-filter value") ?? 10,
        };
      } else if (localName === "pivotTableStyleInfo" && isParent(parent, "pivotTableDefinition")) {
        const styleName = attribute(token, "name")?.trim();
        if (styleName && !customStyleNames.includes(styleName) && styleName !== "PivotStyleLight16") {
          warnings.add(
            "pivot-tables",
            "An Excel PivotTable style was approximated with a supported-model style preset.",
            sheetName,
          );
        }
        style = {
          styleId: customStyleNames.includes(styleName ?? "") ? "none" : pivotStyleId(styleName),
          ...(styleName ? {name: styleName} : {}),
          showRowHeaders: parseBoolean(attribute(token, "showRowHeaders"), true),
          showColumnHeaders: parseBoolean(attribute(token, "showColHeaders"), true),
          bandedRows: parseBoolean(attribute(token, "showRowStripes"), false),
          bandedColumns: parseBoolean(attribute(token, "showColStripes"), false),
        };
      } else if (
        localName === "formats"
        || localName === "conditionalFormats"
        || localName === "chartFormats"
        || localName === "pivotHierarchies"
      ) {
        warnings.add(
          "pivot-tables",
          "Advanced PivotTable formatting metadata is not imported yet.",
          sheetName,
        );
      }
    }
    stack.push({ localName: token.name.localName, namespaceUri: token.name.namespaceUri });
  }

  if (!rootSeen || cacheId === undefined || !location || !collectionsSeen.has("pivotFields")) {
    invalidFile("A PivotTable definition part is incomplete.");
  }
  if (pivotFieldsCount !== undefined && pivotFieldsCount !== pivotFields.length) {
    invalidFile("A PivotTable field count does not match its children.");
  }
  if (rowFieldsCount !== undefined && rowFieldsCount !== rowFieldChildCount) {
    invalidFile("A PivotTable row-field count does not match its children.");
  }
  if (columnFieldsCount !== undefined && columnFieldsCount !== columnFieldChildCount) {
    invalidFile("A PivotTable column-field count does not match its children.");
  }
  if (pageFieldsCount !== undefined && pageFieldsCount !== pageFields.length) {
    invalidFile("A PivotTable page-field count does not match its children.");
  }
  if (dataFieldsCount !== undefined && dataFieldsCount !== dataFieldChildCount) {
    invalidFile("A PivotTable data-field count does not match its children.");
  }
  if (filtersCount !== undefined && filtersCount !== advancedFilterChildCount) {
    invalidFile("A PivotTable advanced-filter count does not match its children.");
  }
  const allPlacedFields = [...rowFieldIndexes, ...columnFieldIndexes, ...pageFields.map((field) => field.fieldIndex)];
  if (allPlacedFields.some((fieldIndex) => fieldIndex >= pivotFields.length)) {
    invalidFile("A PivotTable axis references a missing field.");
  }
  if (new Set(allPlacedFields).size !== allPlacedFields.length) {
    invalidFile("A PivotTable field is placed on multiple axes.");
  }
  if (dataFields.some((field) => field.fieldIndex >= pivotFields.length)) {
    invalidFile("A PivotTable measure references a missing field.");
  }
  if (advancedFilters.some((filter) => (
    filter.fieldIndex >= pivotFields.length
    || !rowFieldIndexes.includes(filter.fieldIndex) && !columnFieldIndexes.includes(filter.fieldIndex)
    || ((filter.kind === "value" || filter.kind === "rank")
      && filter.measureIndex >= dataFields.length)
  ))) invalidFile("A PivotTable advanced filter contains an invalid field reference.");

  const filters: XlsxCorePivotFilterRecord[] = [];
  const pageFieldIndexes = new Set(pageFields.map((field) => field.fieldIndex));
  for (const pageField of pageFields) {
    const field = pivotFields[pageField.fieldIndex];
    const item = pageField.itemIndex === undefined
      ? undefined
      : field?.items[pageField.itemIndex];
    if (item?.sharedItemIndex !== undefined) {
      filters.push({
        kind: "report",
        fieldIndex: pageField.fieldIndex,
        mode: "include",
        sharedItemIndexes: [item.sharedItemIndex],
      });
      continue;
    }
    const hidden = field?.items
      .filter((candidate) => candidate.hidden && candidate.sharedItemIndex !== undefined)
      .map((candidate) => candidate.sharedItemIndex!) ?? [];
    if (hidden.length > 0) {
      filters.push({
        kind: "report",
        fieldIndex: pageField.fieldIndex,
        mode: "exclude",
        sharedItemIndexes: hidden,
      });
    }
  }
  for (const fieldIndex of [...rowFieldIndexes, ...columnFieldIndexes]) {
    if (pageFieldIndexes.has(fieldIndex)) continue;
    const hidden = pivotFields[fieldIndex]!.items
      .filter((item) => item.hidden && item.sharedItemIndex !== undefined)
      .map((item) => item.sharedItemIndex!);
    if (hidden.length > 0) {
      filters.push({ kind: "axis", fieldIndex, mode: "exclude", sharedItemIndexes: hidden });
    }
  }
  filters.push(...advancedFilters);

  const subtotalFieldIndexes = [...rowFieldIndexes, ...columnFieldIndexes]
    .filter((fieldIndex) => pivotFields[fieldIndex]!.defaultSubtotal);
  const showItemsWithNoDataFieldIndexes = allPlacedFields
    .filter((fieldIndex) => pivotFields[fieldIndex]!.showAll);
  const sort = allPlacedFields.flatMap((fieldIndex) => {
    const field = pivotFields[fieldIndex]!;
    const direction = field.sortType;
    if (!direction) return [];
    const measureIndexes = [...new Set(field.autoSortMeasureIndexes)];
    if (field.autoSortScopeSeen && measureIndexes.length !== 1) {
      unsupportedSemantics = true;
      warnings.add(
        "pivot-tables",
        "A PivotTable value sort has an unsupported auto-sort scope.",
        sheetName,
      );
      return [];
    }
    return [{
      fieldIndex,
      direction,
      by: field.autoSortScopeSeen
        ? { kind: "value" as const, measureIndex: measureIndexes[0]! }
        : { kind: "label" as const },
    }];
  });
  if (sort.some((rule) => rule.by.kind === "value" && rule.by.measureIndex >= dataFields.length)) {
    invalidFile("A PivotTable value sort references a missing measure.");
  }
  const grandTotalMode = rowGrandTotals
    ? columnGrandTotals ? "rowsAndColumns" : "rowsOnly"
    : columnGrandTotals ? "columnsOnly" : "off";
  return {
    name,
    cacheId,
    fieldCount: pivotFields.length,
    dataFieldCount: dataFieldChildCount,
    ...(unsupportedSemantics ? { unsupportedSemantics: true } : {}),
    location,
    rowFieldIndexes,
    columnFieldIndexes,
    reportFieldIndexes: pageFields.map((field) => field.fieldIndex),
    filters,
    dataFields,
    grandTotalMode,
    subtotalFieldIndexes,
    reportLayout,
    showItemsWithNoDataFieldIndexes,
    sort,
    style,
  };
}

/** Excel compares PivotTable names on one worksheet case-insensitively. */
export function pivotNameKey(name: string): string {
  return name.normalize("NFC").trim().toUpperCase();
}
