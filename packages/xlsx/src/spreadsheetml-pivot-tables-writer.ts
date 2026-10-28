import {writeXstringXml as writeXml} from "./spreadsheetml-xstring";
import {
  type XmlElementNode,
  type XmlWriteAttribute,
  type XmlWriteNode,
} from "@msheet/ooxml";
import type {
  XlsxCoreCellValue,
  XlsxCorePivotCacheRecord,
  XlsxCorePivotDataFieldRecord,
  XlsxCorePivotFilterRecord,
  XlsxCorePivotTableRecord,
} from "./xlsx-core-records";
import { XlsxWorkbookFormatError } from "./xlsx-workbook";

const SPREADSHEETML_NAMESPACE =
  "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const DOCUMENT_RELATIONSHIPS_NAMESPACE =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const MULTIPLE_PAGE_ITEMS_INDEX = 1_048_832;

function invalidFile(message: string): never {
  throw new XlsxWorkbookFormatError("invalid-file", message);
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

function rangeReference(range: XlsxCorePivotTableRecord["location"]): string {
  const column = (index: number): string => {
    let result = "";
    for (let current = index; current >= 0; current = Math.floor(current / 26) - 1) {
      result = String.fromCharCode(65 + (current % 26)) + result;
    }
    return result;
  };
  const cell = (row: number, col: number) => `${column(col)}${row + 1}`;
  return `${cell(range.start.row, range.start.col)}:${cell(range.end.row, range.end.col)}`;
}

function coreValueKey(value: XlsxCoreCellValue | undefined): string {
  return value ? `${value.kind}:${JSON.stringify(value.value)}` : "blank";
}

function writeCacheValue(value: XlsxCoreCellValue | undefined): XmlElementNode {
  if (!value) return element("m");
  if (value.kind === "string") return element("s", [plainAttribute("v", value.value)]);
  if (value.kind === "number") return element("n", [plainAttribute("v", String(value.value))]);
  if (value.kind === "boolean") return element("b", [plainAttribute("v", value.value ? "1" : "0")]);
  if (value.kind === "date") return element("d", [plainAttribute("v", value.value)]);
  return element("e", [plainAttribute("v", value.value)]);
}

// Both cache writers use this order: derived fields have no record column.
function databaseFieldOrdinals(cache: XlsxCorePivotCacheRecord) {
  let ordinal = 0;
  return cache.fields.map(field => field.databaseField === false ? undefined : ordinal++);
}

function sharedItemTypeAttributes(
  values: readonly (XlsxCoreCellValue | undefined)[],
): XmlWriteAttribute[] {
  // Office treats booleans and errors as strings for these flags, and blanks
  // as semi-mixed but not mixed. Emit false for true-default attributes.
  // MS-OI29500 §2.1.797 (sharedItems), notes e and g–j.
  const kinds = new Set<string>();
  let containsBlank = false;
  let integersOnly = true;
  for (const value of values) {
    if (!value) containsBlank = true;
    else if (value.kind === "number") {
      kinds.add("number");
      integersOnly &&= Number.isInteger(value.value);
    } else kinds.add(value.kind === "date" ? "date" : "string");
  }
  const containsString = kinds.has("string"), containsNumber = kinds.has("number");
  const attributes: XmlWriteAttribute[] = [];
  if (!containsString) {
    attributes.push(plainAttribute("containsString", "0"));
    if (!containsBlank) attributes.push(plainAttribute("containsSemiMixedTypes", "0"));
    if (!containsNumber) attributes.push(plainAttribute("containsNonDate", "0"));
  }
  if (kinds.has("date")) attributes.push(plainAttribute("containsDate", "1"));
  if (containsBlank) attributes.push(plainAttribute("containsBlank", "1"));
  if (kinds.size > 1) attributes.push(plainAttribute("containsMixedTypes", "1"));
  if (containsNumber) {
    attributes.push(plainAttribute("containsNumber", "1"));
    if (integersOnly) attributes.push(plainAttribute("containsInteger", "1"));
  }
  return attributes;
}

function writeSharedItems(
  localName: "sharedItems" | "groupItems",
  items: XlsxCorePivotCacheRecord["fields"][number]["sharedItems"],
  recordValues: readonly (XlsxCoreCellValue | undefined)[] = [],
): XmlElementNode {
  return element(
    localName,
    [
      plainAttribute("count", String(items.length)),
      ...(localName === "sharedItems" ? sharedItemTypeAttributes([...items.map(item => item.value), ...recordValues]) : []),
    ],
    items.map((item) => writeCacheValue(item.value)),
  );
}

export function writeSpreadsheetMlPivotCacheDefinition(
  cache: XlsxCorePivotCacheRecord,
  sheetNames: readonly string[],
  recordsRelationshipId: string,
): Uint8Array {
  if (!cache.source) invalidFile(`PivotCache ${cache.cacheId} has no exportable source.`);
  const source = cache.source;
  const worksheetSource = source.kind === "table"
    ? element("worksheetSource", [plainAttribute("name", source.tableName)])
    : (() => {
        const sheetName = sheetNames[source.sheetIndex];
        if (!sheetName) invalidFile(`PivotCache ${cache.cacheId} targets a missing worksheet.`);
        return element("worksheetSource", [
          plainAttribute("ref", rangeReference(source.range)),
          plainAttribute("sheet", sheetName),
        ]);
      })();
  const ordinals = databaseFieldOrdinals(cache);
  const cacheFields = cache.fields.map((field, fieldIndex) => {
    const grouping = field.grouping;
    const range = grouping?.range;
    const fieldGroup = grouping
      ? element("fieldGroup", [
          ...(grouping.parentFieldIndex !== undefined
            ? [plainAttribute("par", String(grouping.parentFieldIndex))]
            : []),
          ...(grouping.baseFieldIndex !== undefined
            ? [plainAttribute("base", String(grouping.baseFieldIndex))]
            : []),
        ], [
          ...(range
            ? [element("rangePr", [
                plainAttribute("autoStart", range.autoStart ? "1" : "0"),
                plainAttribute("autoEnd", range.autoEnd ? "1" : "0"),
                plainAttribute("groupBy", range.groupBy),
                ...(range.startNumber !== undefined
                  ? [plainAttribute("startNum", String(range.startNumber))]
                  : []),
                ...(range.endNumber !== undefined
                  ? [plainAttribute("endNum", String(range.endNumber))]
                  : []),
                ...(range.startDate !== undefined
                  ? [plainAttribute("startDate", range.startDate)]
                  : []),
                ...(range.endDate !== undefined
                  ? [plainAttribute("endDate", range.endDate)]
                  : []),
                ...(range.interval !== undefined
                  ? [plainAttribute("groupInterval", String(range.interval))]
                  : []),
              ])]
            : []),
          ...(grouping.discreteItemIndexes
            ? [element("discretePr", [
                plainAttribute("count", String(grouping.discreteItemIndexes.length)),
              ], grouping.discreteItemIndexes.map((index) => (
                element("x", [plainAttribute("v", String(index))])
              )))]
            : []),
          ...(grouping.groupItems.length > 0
            ? [writeSharedItems("groupItems", grouping.groupItems)]
            : []),
        ])
      : undefined;
    return element("cacheField", [
      plainAttribute("name", field.name),
      plainAttribute("numFmtId", "0"),
      ...(field.databaseField === false ? [plainAttribute("databaseField", "0")] : []),
    ], [
      ...(field.databaseField === false ? [] : [writeSharedItems("sharedItems", field.sharedItems, (cache.records ?? []).map(record => record[ordinals[fieldIndex]!]))]),
      ...(fieldGroup ? [fieldGroup] : []),
    ]);
  });
  const root = element("pivotCacheDefinition", [
    relationshipAttribute("id", recordsRelationshipId),
    plainAttribute("saveData", "1"),
    plainAttribute("refreshOnLoad", cache.refreshOnLoad ? "1" : "0"),
    plainAttribute("recordCount", String(cache.records?.length ?? 0)),
    plainAttribute("createdVersion", "3"),
    plainAttribute("refreshedVersion", "8"),
    plainAttribute("minRefreshableVersion", "3"),
  ], [
    element("cacheSource", [plainAttribute("type", "worksheet")], [worksheetSource]),
    element("cacheFields", [plainAttribute("count", String(cacheFields.length))], cacheFields),
  ]);
  return writeXml({
    ...root,
    namespaces: [
      {prefix: "r", namespaceUri: DOCUMENT_RELATIONSHIPS_NAMESPACE},
    ],
  });
}

export function writeSpreadsheetMlPivotCacheRecords(
  cache: XlsxCorePivotCacheRecord,
): Uint8Array {
  const ordinals = databaseFieldOrdinals(cache);
  const recordFields = cache.fields.filter((_, index) => ordinals[index] !== undefined);
  const sharedIndexes = recordFields.map((field) => new Map(
    field.sharedItems.map((item, index) => [coreValueKey(item.value), index]),
  ));
  const records = (cache.records ?? []).map((record) => {
    if (record.length !== recordFields.length) {
      invalidFile(`PivotCache ${cache.cacheId} record width does not match its fields.`);
    }
    return element("r", [], record.map((value, fieldIndex) => {
      const index = sharedIndexes[fieldIndex]?.get(coreValueKey(value));
      if (index === undefined) {
        return writeCacheValue(value);
      }
      return element("x", [plainAttribute("v", String(index))]);
    }));
  });
  return writeXml(element("pivotCacheRecords", [
    plainAttribute("count", String(records.length)),
  ], records));
}

const AGGREGATIONS: Readonly<Record<XlsxCorePivotDataFieldRecord["aggregation"], string>> = {
  sum: "sum",
  count: "count",
  countNumbers: "countNums",
  average: "average",
  min: "min",
  max: "max",
};

const VALUE_CALCULATIONS: Readonly<Record<NonNullable<XlsxCorePivotDataFieldRecord["valueCalculation"]>, string>> = {
  normal: "normal",
  percentOfGrandTotal: "percentOfTotal",
  percentOfRowTotal: "percentOfRow",
  percentOfColumnTotal: "percentOfCol",
};

const BUILT_IN_NUMBER_FORMAT_IDS = new Map<string, number>([
  ["General", 0],
  ["0", 1],
  ["0.00", 2],
  ["#,##0", 3],
  ["#,##0.00", 4],
  ["0%", 9],
  ["0.00%", 10],
  ["0.00E+00", 11],
  ["# ?/?", 12],
  ["# ??/??", 13],
  ["mm-dd-yy", 14],
  ["h:mm", 20],
  ["h:mm:ss", 21],
  ["m/d/yy h:mm", 22],
  ["@", 49],
]);

function itemFilterForField(
  filters: readonly XlsxCorePivotFilterRecord[],
  fieldIndex: number,
): Extract<XlsxCorePivotFilterRecord, { kind: "report" | "axis" }> | undefined {
  return filters.find((filter): filter is Extract<
    XlsxCorePivotFilterRecord,
    { kind: "report" | "axis" }
  > => (
    (filter.kind === "report" || filter.kind === "axis")
    && filter.fieldIndex === fieldIndex
  ));
}

function isItemHidden(
  filter: Extract<XlsxCorePivotFilterRecord, { kind: "report" | "axis" }> | undefined,
  itemIndex: number,
): boolean {
  if (!filter) return false;
  const selected = filter.sharedItemIndexes.includes(itemIndex);
  return filter.mode === "include" ? !selected : selected;
}

const LABEL_FILTER_TYPES: Readonly<Record<
  Extract<XlsxCorePivotFilterRecord, { kind: "label" }>["operator"],
  string
>> = {
  equals: "captionEqual",
  notEquals: "captionNotEqual",
  beginsWith: "captionBeginsWith",
  endsWith: "captionEndsWith",
  contains: "captionContains",
  doesNotContain: "captionNotContains",
};

const VALUE_FILTER_TYPES: Readonly<Record<
  Extract<XlsxCorePivotFilterRecord, { kind: "value" }>["operator"],
  string
>> = {
  equals: "valueEqual",
  notEquals: "valueNotEqual",
  greaterThan: "valueGreaterThan",
  greaterThanOrEqual: "valueGreaterThanOrEqual",
  lessThan: "valueLessThan",
  lessThanOrEqual: "valueLessThanOrEqual",
  between: "valueBetween",
  notBetween: "valueNotBetween",
};

const VALUE_FILTER_OPERATORS: Readonly<Record<
  Exclude<Extract<XlsxCorePivotFilterRecord, { kind: "value" }>["operator"], "between" | "notBetween">,
  string
>> = {
  equals: "equal",
  notEquals: "notEqual",
  greaterThan: "greaterThan",
  greaterThanOrEqual: "greaterThanOrEqual",
  lessThan: "lessThan",
  lessThanOrEqual: "lessThanOrEqual",
};

function escapeAutoFilterPattern(value: string): string {
  return value.replace(/[~*?]/g, (character) => `~${character}`);
}

function labelAutoFilterPattern(
  filter: Extract<XlsxCorePivotFilterRecord, { kind: "label" }>,
): { operator: "equal" | "notEqual"; value: string } {
  const escaped = escapeAutoFilterPattern(filter.value);
  switch (filter.operator) {
    case "equals": return { operator: "equal", value: escaped };
    case "notEquals": return { operator: "notEqual", value: escaped };
    case "beginsWith": return { operator: "equal", value: `${escaped}*` };
    case "endsWith": return { operator: "equal", value: `*${escaped}` };
    case "contains": return { operator: "equal", value: `*${escaped}*` };
    case "doesNotContain": return { operator: "notEqual", value: `*${escaped}*` };
  }
}

function writeAdvancedPivotFilter(
  filter: Exclude<XlsxCorePivotFilterRecord, { kind: "report" | "axis" }>,
  id: number,
): XmlElementNode {
  const attributes: XmlWriteAttribute[] = [
    plainAttribute("fld", String(filter.fieldIndex)),
    plainAttribute("type", filter.kind === "label"
      ? LABEL_FILTER_TYPES[filter.operator]
      : filter.kind === "value" ? VALUE_FILTER_TYPES[filter.operator] : "count"),
    plainAttribute("id", String(id)),
    ...(filter.kind === "label"
      ? [plainAttribute("stringValue1", filter.value)]
      : [plainAttribute("iMeasureFld", String(filter.measureIndex))]),
  ];
  let criterion: XmlElementNode;
  if (filter.kind === "label") {
    const pattern = labelAutoFilterPattern(filter);
    criterion = element("customFilters", [], [element("customFilter", [
      ...(pattern.operator === "equal" ? [] : [plainAttribute("operator", pattern.operator)]),
      plainAttribute("val", pattern.value),
    ])]);
  } else if (filter.kind === "rank") {
    criterion = element("top10", [
      ...(filter.direction === "bottom" ? [plainAttribute("top", "0")] : []),
      plainAttribute("percent", "0"),
      plainAttribute("val", String(filter.count)),
    ]);
  } else if (filter.operator === "between" || filter.operator === "notBetween") {
    criterion = element("customFilters", [
      plainAttribute("and", filter.operator === "between" ? "1" : "0"),
    ], [
      element("customFilter", [
        plainAttribute("operator", filter.operator === "between" ? "greaterThanOrEqual" : "lessThan"),
        plainAttribute("val", String(filter.value)),
      ]),
      element("customFilter", [
        plainAttribute("operator", filter.operator === "between" ? "lessThanOrEqual" : "greaterThan"),
        plainAttribute("val", String(filter.secondValue)),
      ]),
    ]);
  } else {
    const operator = VALUE_FILTER_OPERATORS[filter.operator];
    criterion = element("customFilters", [], [element("customFilter", [
      ...(operator === "equal" ? [] : [plainAttribute("operator", operator)]),
      plainAttribute("val", String(filter.value)),
    ])]);
  }
  return element("filter", attributes, [
    element("autoFilter", [plainAttribute("ref", "A1")], [
      element("filterColumn", [plainAttribute("colId", "0")], [criterion]),
    ]),
  ]);
}

function writeValueSortScope(measureIndex: number): XmlElementNode {
  return element("autoSortScope", [], [element("pivotArea", [
    plainAttribute("dataOnly", "0"),
    plainAttribute("outline", "0"),
    plainAttribute("fieldPosition", "0"),
  ], [element("references", [plainAttribute("count", "1")], [
    element("reference", [
      plainAttribute("field", String(4_294_967_294)),
      plainAttribute("count", "1"),
      plainAttribute("selected", "0"),
    ], [element("x", [plainAttribute("v", String(measureIndex))])]),
  ])])]);
}

export function writeSpreadsheetMlPivotTableDefinition(
  pivot: XlsxCorePivotTableRecord,
  cache: XlsxCorePivotCacheRecord,
): Uint8Array {
  if (pivot.fieldCount !== cache.fields.length) {
    invalidFile(`PivotTable ${JSON.stringify(pivot.name)} does not match its PivotCache fields.`);
  }
  const rowFields = new Set(pivot.rowFieldIndexes);
  const columnFields = new Set(pivot.columnFieldIndexes);
  const reportFields = new Set(pivot.reportFieldIndexes);
  const placedFields = [
    ...pivot.rowFieldIndexes,
    ...pivot.columnFieldIndexes,
    ...pivot.reportFieldIndexes,
  ];
  if (
    placedFields.some((fieldIndex) => (
      !Number.isInteger(fieldIndex) || fieldIndex < 0 || fieldIndex >= cache.fields.length
    ))
    || new Set(placedFields).size !== placedFields.length
  ) invalidFile(`PivotTable ${JSON.stringify(pivot.name)} has invalid field placement.`);
  for (const filter of pivot.filters) {
    const correctlyPlaced = filter.kind === "report"
      ? reportFields.has(filter.fieldIndex)
      : rowFields.has(filter.fieldIndex) || columnFields.has(filter.fieldIndex);
    if (
      !correctlyPlaced
      || !cache.fields[filter.fieldIndex]
      || (
        (filter.kind === "report" || filter.kind === "axis")
        && filter.sharedItemIndexes.some((itemIndex) => (
          !cache.fields[filter.fieldIndex]?.sharedItems[itemIndex]
        ))
      )
      || (
        (filter.kind === "value" || filter.kind === "rank")
        && (
          !Number.isInteger(filter.measureIndex)
          || filter.measureIndex < 0
          || filter.measureIndex >= pivot.dataFields.length
        )
      )
      || (filter.kind === "value" && (
        !Number.isFinite(filter.value)
        || ((filter.operator === "between" || filter.operator === "notBetween")
          && !Number.isFinite(filter.secondValue))
      ))
      || (filter.kind === "rank" && (!Number.isInteger(filter.count) || filter.count <= 0))
    ) invalidFile(`PivotTable ${JSON.stringify(pivot.name)} has an invalid filter.`);
  }
  const dataFields = new Set(pivot.dataFields.map((field) => field.fieldIndex));
  const subtotalFields = new Set(pivot.subtotalFieldIndexes);
  const showNoDataFields = new Set(pivot.showItemsWithNoDataFieldIndexes);
  for (const sort of pivot.sort) {
    if (
      !rowFields.has(sort.fieldIndex)
      && !columnFields.has(sort.fieldIndex)
      || (sort.by.kind === "value" && (
        !Number.isInteger(sort.by.measureIndex)
        || sort.by.measureIndex < 0
        || sort.by.measureIndex >= pivot.dataFields.length
      ))
    ) invalidFile(`PivotTable ${JSON.stringify(pivot.name)} has an invalid sort.`);
  }
  const sortByField = new Map(pivot.sort.map((sort) => [sort.fieldIndex, sort]));
  const pivotFields = cache.fields.map((field, fieldIndex) => {
    const filter = itemFilterForField(pivot.filters, fieldIndex);
    const advancedFilters = pivot.filters.filter((candidate) => (
      candidate.fieldIndex === fieldIndex
      && candidate.kind !== "report"
      && candidate.kind !== "axis"
    ));
    const sort = sortByField.get(fieldIndex);
    const axis = rowFields.has(fieldIndex)
      ? "axisRow"
      : columnFields.has(fieldIndex) ? "axisCol" : reportFields.has(fieldIndex) ? "axisPage" : undefined;
    const itemNodes = axis
      ? [
          ...field.sharedItems.map((_, itemIndex) => element("item", [
            plainAttribute("x", String(itemIndex)),
            ...(isItemHidden(filter, itemIndex) ? [plainAttribute("h", "1")] : []),
          ])),
          ...(subtotalFields.has(fieldIndex)
            ? [element("item", [plainAttribute("t", "default")])]
            : []),
        ]
      : [];
    return element("pivotField", [
      ...(axis ? [plainAttribute("axis", axis)] : []),
      ...(dataFields.has(fieldIndex) ? [plainAttribute("dataField", "1")] : []),
      ...(advancedFilters.some((candidate) => candidate.kind === "value" || candidate.kind === "rank")
        ? [plainAttribute("measureFilter", "1")]
        : []),
      plainAttribute("defaultSubtotal", subtotalFields.has(fieldIndex) ? "1" : "0"),
      plainAttribute("showAll", showNoDataFields.has(fieldIndex) ? "1" : "0"),
      ...(sort
        ? [plainAttribute("sortType", sort.direction)]
        : []),
    ], [
      ...(itemNodes.length > 0
        ? [element("items", [plainAttribute("count", String(itemNodes.length))], itemNodes)]
        : []),
      ...(sort?.by.kind === "value" ? [writeValueSortScope(sort.by.measureIndex)] : []),
    ]);
  });
  const rowFieldNodes = pivot.rowFieldIndexes.map((fieldIndex) => (
    element("field", [plainAttribute("x", String(fieldIndex))])
  ));
  const columnFieldIndexes = [
    ...pivot.columnFieldIndexes,
    ...(pivot.dataFields.length > 1 ? [-2] : []),
  ];
  const columnFieldNodes = columnFieldIndexes.map((fieldIndex) => (
    element("field", [plainAttribute("x", String(fieldIndex))])
  ));
  const pageFieldNodes = [...reportFields].map((fieldIndex) => {
    const filter = itemFilterForField(pivot.filters, fieldIndex);
    const item = filter?.kind === "report"
      && filter.mode === "include"
      && filter.sharedItemIndexes.length === 1
      ? filter.sharedItemIndexes[0]!
      : MULTIPLE_PAGE_ITEMS_INDEX;
    return element("pageField", [
      plainAttribute("fld", String(fieldIndex)),
      plainAttribute("item", String(item)),
      plainAttribute("hier", "-1"),
    ]);
  });
  const dataFieldNodes = pivot.dataFields.map((field) => element("dataField", [
    plainAttribute("name", field.name),
    plainAttribute("fld", String(field.fieldIndex)),
    plainAttribute("subtotal", AGGREGATIONS[field.aggregation]),
    plainAttribute("showDataAs", VALUE_CALCULATIONS[field.valueCalculation ?? "normal"]),
    ...(field.displayFormat && BUILT_IN_NUMBER_FORMAT_IDS.has(field.displayFormat)
      ? [plainAttribute("numFmtId", String(BUILT_IN_NUMBER_FORMAT_IDS.get(field.displayFormat)))]
      : [plainAttribute("numFmtId", "0")]),
  ]));
  const styleName = pivot.style.name ?? (pivot.style.styleId === "lightGreen"
    ? "PivotStyleLight16"
    : pivot.style.styleId === "mediumGreen" ? "PivotStyleMedium4" : undefined);
  const headerRowCount = Math.max(1, pivot.columnFieldIndexes.length + 1);
  const rowHeaderColumnCount = pivot.reportLayout === "compact"
    ? 1
    : Math.max(1, pivot.rowFieldIndexes.length);
  const advancedFilterNodes = pivot.filters
    .filter((filter): filter is Exclude<
      XlsxCorePivotFilterRecord,
      { kind: "report" | "axis" }
    > => filter.kind !== "report" && filter.kind !== "axis")
    .map((filter, index) => writeAdvancedPivotFilter(filter, index + 1));
  return writeXml(element("pivotTableDefinition", [
    plainAttribute("name", pivot.name),
    plainAttribute("cacheId", String(pivot.cacheId)),
    plainAttribute("dataCaption", "Values"),
    plainAttribute("createdVersion", "3"),
    plainAttribute("updatedVersion", "8"),
    plainAttribute("minRefreshableVersion", "3"),
    plainAttribute("useAutoFormatting", "1"),
    plainAttribute("rowGrandTotals", pivot.grandTotalMode === "rowsAndColumns" || pivot.grandTotalMode === "rowsOnly" ? "1" : "0"),
    plainAttribute("colGrandTotals", pivot.grandTotalMode === "rowsAndColumns" || pivot.grandTotalMode === "columnsOnly" ? "1" : "0"),
    plainAttribute("compact", pivot.reportLayout === "compact" ? "1" : "0"),
    plainAttribute("compactData", pivot.reportLayout === "compact" ? "1" : "0"),
    plainAttribute("outline", pivot.reportLayout === "outline" ? "1" : "0"),
    plainAttribute("outlineData", pivot.reportLayout === "outline" ? "1" : "0"),
  ], [
    element("location", [
      plainAttribute("ref", rangeReference(pivot.location)),
      plainAttribute("firstHeaderRow", "0"),
      plainAttribute("firstDataRow", String(headerRowCount)),
      plainAttribute("firstDataCol", String(rowHeaderColumnCount)),
    ]),
    element("pivotFields", [plainAttribute("count", String(pivotFields.length))], pivotFields),
    ...(rowFieldNodes.length > 0
      ? [element("rowFields", [plainAttribute("count", String(rowFieldNodes.length))], rowFieldNodes)]
      : []),
    ...(columnFieldNodes.length > 0
      ? [element("colFields", [plainAttribute("count", String(columnFieldNodes.length))], columnFieldNodes)]
      : []),
    ...(pageFieldNodes.length > 0
      ? [element("pageFields", [plainAttribute("count", String(pageFieldNodes.length))], pageFieldNodes)]
      : []),
    element("dataFields", [plainAttribute("count", String(dataFieldNodes.length))], dataFieldNodes),
    element("pivotTableStyleInfo", [
      ...(styleName ? [plainAttribute("name", styleName)] : []),
      plainAttribute("showRowHeaders", pivot.style.showRowHeaders ? "1" : "0"),
      plainAttribute("showColHeaders", pivot.style.showColumnHeaders ? "1" : "0"),
      plainAttribute("showRowStripes", pivot.style.bandedRows ? "1" : "0"),
      plainAttribute("showColStripes", pivot.style.bandedColumns ? "1" : "0"),
      plainAttribute("showLastColumn", "0"),
    ]),
    ...(advancedFilterNodes.length > 0
      ? [element("filters", [plainAttribute("count", String(advancedFilterNodes.length))], advancedFilterNodes)]
      : []),
  ]));
}
