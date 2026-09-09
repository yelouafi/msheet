import {
  createBorderEdgeKey,
  getOwnerCellForBorderEdge,
  normalizeBorderEdge,
  parseBorderEdgeKey,
} from "@msheet/core/borders";
import { normalizeBounds, type RectBounds } from "@msheet/core/bounds";
import { normalizeChartSpec } from "@msheet/core/charts";
import {
  getNamedRangeScope,
  getNamedRangeStorageKey,
  isValidNamedRangeName,
  normalizeNamedRangeKey,
  resolveNamedRange,
} from "@msheet/core/named-ranges";
import { normalizeSheetObjectAnchor } from "@msheet/core/sheet-objects";
import { numberBackend } from "@msheet/core/numeric";
import {
  doSpreadsheetTableRangesOverlap,
  getSpreadsheetTableDataBodyBounds,
  isValidSpreadsheetTableName,
  normalizeSpreadsheetTableNameKey,
} from "@msheet/core/tables";
import type {
  BorderStyle,
  CellCoord,
  CellRange,
  ChartCellReference,
  ChartDataSource,
  ChartRangeReference,
  ChartSheetObjectSpec,
  ConditionalFormatRule,
  DataValidationRule,
  NamedRange,
  SelectionRange,
  SheetObject,
  SpreadsheetTable,
  Worksheet,
} from "@msheet/core/types";
import {
  normalizeConditionalFormatRule,
  type ConditionalFormatNormalizationOptions,
} from "@msheet/conditional-formatting";
import type { SpreadsheetDocumentState } from "./document-state";
import { normalizeDataValidationRule } from "./data-validation";
import { getGeneratedIdOrdinal } from "./generated-id";
import {
  createPersistedPivotDefinition,
  PIVOT_DEFINITION_SCHEMA_VERSION,
  type PersistedPivotDefinition,
  type PivotDefinition,
  type PivotSource,
} from "./pivot";
import { validatePivotDefinition } from "./pivot/pipeline/validate-definition";
import type { WorkbookDocument } from "./workbook-kernel-shared";

function fail(message: string): never {
  throw new TypeError(`Workbook document ${message}`);
}

function gridForSheet(
  document: SpreadsheetDocumentState,
  sheet: Worksheet,
): { rows: number; cols: number } {
  return {
    rows: sheet.gridRows ?? document.config.rows,
    cols: sheet.gridCols ?? document.config.cols,
  };
}

function isGridCoord(
  coord: CellCoord,
  grid: { rows: number; cols: number },
): boolean {
  return Number.isSafeInteger(coord.row)
    && Number.isSafeInteger(coord.col)
    && coord.row >= 0
    && coord.col >= 0
    && coord.row < grid.rows
    && coord.col < grid.cols;
}

export function isExactDeletedRangeDataValidationSourceBroken(
  value: unknown,
): boolean {
  return isRecord(value)
    && Object.keys(value).length === 1
    && value.code === "deletedRange";
}

export function areRangesContainedByGrid(
  ranges: readonly SelectionRange[],
  grid: { rows: number; cols: number },
): boolean {
  return ranges.every((range) => {
    const bounds = normalizeBounds(range);
    return isGridCoord(bounds.topLeft, grid)
      && isGridCoord(bounds.bottomRight, grid);
  });
}

function requireRangeInSheet(
  document: SpreadsheetDocumentState,
  sheetId: string,
  range: SelectionRange | CellRange,
  label: string,
): RectBounds {
  const sheet = document.sheets[sheetId];
  if (!sheet) fail(`${label} targets missing worksheet "${sheetId}".`);
  const bounds = normalizeBounds(range);
  const grid = gridForSheet(document, sheet);
  if (
    !isGridCoord(bounds.topLeft, grid)
    || !isGridCoord(bounds.bottomRight, grid)
  ) {
    fail(`${label} is outside worksheet "${sheetId}".`);
  }
  if (
    "sheet" in range
    && range.sheet !== undefined
    && range.sheet !== sheet.name
  ) {
    fail(`${label} has a foreign worksheet qualifier.`);
  }
  return bounds;
}

function requireCanonicalGeneratedId(id: string, prefix: string): void {
  if (typeof id !== "string" || id.trim().length === 0) {
    fail("contains a blank durable identity.");
  }
  getGeneratedIdOrdinal(id, prefix);
}

interface MergeSweepEvent {
  columnEnd: number;
  columnStart: number;
  key: string;
  kind: "end" | "start";
  row: number;
}

class RangeCoverageIndex {
  private readonly lazy: Int32Array;
  private readonly maximum: Int32Array;

  constructor(private readonly size: number) {
    this.lazy = new Int32Array(Math.max(1, size * 4));
    this.maximum = new Int32Array(Math.max(1, size * 4));
  }

  add(start: number, end: number, delta: 1 | -1): void {
    this.addWithin(1, 0, this.size - 1, start, end, delta);
  }

  hasCoverage(start: number, end: number): boolean {
    return this.maximumWithin(1, 0, this.size - 1, start, end, 0) > 0;
  }

  private addWithin(
    node: number,
    left: number,
    right: number,
    start: number,
    end: number,
    delta: 1 | -1,
  ): void {
    if (start <= left && right <= end) {
      this.lazy[node] += delta;
      this.maximum[node] += delta;
      return;
    }
    const middle = Math.floor((left + right) / 2);
    if (start <= middle) this.addWithin(node * 2, left, middle, start, end, delta);
    if (end > middle) this.addWithin(node * 2 + 1, middle + 1, right, start, end, delta);
    this.maximum[node] = this.lazy[node] + Math.max(
      this.maximum[node * 2]!,
      this.maximum[node * 2 + 1]!,
    );
  }

  private maximumWithin(
    node: number,
    left: number,
    right: number,
    start: number,
    end: number,
    inherited: number,
  ): number {
    if (start <= left && right <= end) return inherited + this.maximum[node]!;
    const nextInherited = inherited + this.lazy[node]!;
    const middle = Math.floor((left + right) / 2);
    let maximum = 0;
    if (start <= middle) {
      maximum = this.maximumWithin(
        node * 2,
        left,
        middle,
        start,
        end,
        nextInherited,
      );
    }
    if (end > middle) {
      maximum = Math.max(
        maximum,
        this.maximumWithin(
          node * 2 + 1,
          middle + 1,
          right,
          start,
          end,
          nextInherited,
        ),
      );
    }
    return maximum;
  }
}

function validateMergeOverlaps(
  sheet: Worksheet,
  merges: readonly (readonly [string, RectBounds])[],
): void {
  if (merges.length < 2) return;
  const columns = [...new Set(merges.flatMap(([, bounds]) => [
    bounds.topLeft.col,
    bounds.bottomRight.col,
  ]))].sort((left, right) => left - right);
  const columnIndexes = new Map(columns.map((column, index) => [column, index]));
  const events: MergeSweepEvent[] = [];
  for (const [key, bounds] of merges) {
    events.push({
      columnStart: columnIndexes.get(bounds.topLeft.col)!,
      columnEnd: columnIndexes.get(bounds.bottomRight.col)!,
      key,
      kind: "start",
      row: bounds.topLeft.row,
    }, {
      columnStart: columnIndexes.get(bounds.topLeft.col)!,
      columnEnd: columnIndexes.get(bounds.bottomRight.col)!,
      key,
      kind: "end",
      row: bounds.bottomRight.row,
    });
  }
  events.sort((left, right) => (
    left.row - right.row
    || (left.kind === right.kind ? 0 : left.kind === "start" ? -1 : 1)
  ));

  const coverage = new RangeCoverageIndex(columns.length);
  for (const event of events) {
    if (event.kind === "end") {
      coverage.add(event.columnStart, event.columnEnd, -1);
      continue;
    }
    if (coverage.hasCoverage(event.columnStart, event.columnEnd)) {
      fail(`worksheet "${sheet.id}" merge "${event.key}" overlaps another merge.`);
    }
    coverage.add(event.columnStart, event.columnEnd, 1);
  }
}

export function isCanonicalBorderEdgeOwnerInGrid(
  key: string,
  owner: "start" | "end",
  grid: { rows: number; cols: number },
): boolean {
  const parsed = parseBorderEdgeKey(key);
  if (!parsed || createBorderEdgeKey(parsed.axis, parsed.line, parsed.offset) !== key) {
    return false;
  }
  const ownerCoord = getOwnerCellForBorderEdge(parsed, owner);
  return ownerCoord !== null && isGridCoord(ownerCoord, grid);
}

function validateMergeAndBorderInvariants(
  document: SpreadsheetDocumentState,
  sheet: Worksheet,
): void {
  const grid = gridForSheet(document, sheet);
  const merges = Object.entries(sheet.merges).map(([key, merge]) => (
    [key, normalizeBounds(merge)] as const
  ));
  for (const [key, bounds] of merges) {
    if (
      bounds.topLeft.row === bounds.bottomRight.row
      && bounds.topLeft.col === bounds.bottomRight.col
    ) {
      fail(`worksheet "${sheet.id}" merge "${key}" contains only one cell.`);
    }
  }
  validateMergeOverlaps(sheet, merges);

  for (const [key, edge] of Object.entries(sheet.borderEdges)) {
    const parsed = parseBorderEdgeKey(key);
    if (!parsed || createBorderEdgeKey(parsed.axis, parsed.line, parsed.offset) !== key) {
      fail(`worksheet "${sheet.id}" border key "${key}" is not canonical.`);
    }
    const normalized = normalizeBorderEdge(edge);
    for (const owner of ["start", "end"] as const) {
      const contribution = normalized[owner];
      if (!contribution) continue;
      if (!isCanonicalBorderEdgeOwnerInGrid(key, owner, grid)) {
        fail(`worksheet "${sheet.id}" border "${key}" has an out-of-grid ${owner} owner.`);
      }
      if (
        !Number.isSafeInteger(contribution.order)
        || contribution.order < 0
        || contribution.order >= Number.MAX_SAFE_INTEGER
      ) {
        fail(`worksheet "${sheet.id}" border "${key}" has an invalid write order.`);
      }
    }
  }
}

function validateTableColumnInvariants(
  table: SpreadsheetTable,
  tableBounds: RectBounds,
): void {
  validateSpreadsheetTableFields(table, `table "${table.id}"`);
  const width = tableBounds.bottomRight.col - tableBounds.topLeft.col + 1;
  if (table.columns.length !== width) {
    fail(`table "${table.id}" column count does not match its range width.`);
  }
  const ids = new Set<string>();
  const names = new Set<string>();
  const body = getSpreadsheetTableDataBodyBounds(table);
  for (let index = 0; index < table.columns.length; index += 1) {
    const column = table.columns[index]!;
    if (typeof column.id !== "string" || column.id.trim().length === 0 || ids.has(column.id)) {
      fail(`table "${table.id}" contains a blank or duplicate column id.`);
    }
    ids.add(column.id);
    const name = typeof column.name === "string" ? column.name.trim() : "";
    const nameKey = name.toLocaleUpperCase();
    if (name.length === 0 || names.has(nameKey)) {
      fail(`table "${table.id}" contains a blank or duplicate column name.`);
    }
    names.add(nameKey);
    if (column.index !== index) {
      fail(`table "${table.id}" column "${column.id}" has a noncanonical index.`);
    }
    for (const [rowText, value] of Object.entries(column.calculatedFormulaOverrides ?? {})) {
      const row = Number(rowText);
      if (
        !body
        || !/^(0|[1-9]\d*)$/.test(rowText)
        || !Number.isSafeInteger(row)
        || row < body.topLeft.row
        || row > body.bottomRight.row
        || value !== true
      ) {
        fail(`table "${table.id}" column "${column.id}" has an invalid formula override.`);
      }
    }
  }

  const filter = table.filter;
  if (!filter) return;
  for (const key of Object.keys(filter.criteria)) {
    const col = Number(key);
    if (
      !/^(0|[1-9]\d*)$/.test(key)
      || !Number.isSafeInteger(col)
      || col < tableBounds.topLeft.col
      || col > tableBounds.bottomRight.col
    ) {
      fail(`table "${table.id}" filter targets an invalid column.`);
    }
  }
  if (
    filter.sort
    && (
      !Number.isSafeInteger(filter.sort.col)
      || filter.sort.col < tableBounds.topLeft.col
      || filter.sort.col > tableBounds.bottomRight.col
    )
  ) {
    fail(`table "${table.id}" sort targets an invalid column.`);
  }
}

const TABLE_STYLE_BOOLEAN_FIELDS = [
  "showHeaderRow",
  "showFilterButtons",
  "bandedRows",
  "bandedColumns",
  "firstColumn",
  "lastColumn",
] as const;

const TABLE_TOTAL_FUNCTIONS = new Set([
  "none",
  "sum",
  "average",
  "count",
  "countNums",
  "min",
  "max",
  "stdDev",
  "var",
]);

function validateSpreadsheetTableFields(value: unknown, label: string): void {
  if (!isRecord(value)) fail(`${label} is malformed.`);
  if (typeof value.hasHeaders !== "boolean") {
    fail(`${label} has invalid header metadata.`);
  }
  if (value.showTotals !== undefined && typeof value.showTotals !== "boolean") {
    fail(`${label} has invalid totals-row metadata.`);
  }
  if (value.style !== undefined) {
    if (!isRecord(value.style)) fail(`${label} has invalid style metadata.`);
    for (const field of TABLE_STYLE_BOOLEAN_FIELDS) {
      if (value.style[field] !== undefined && typeof value.style[field] !== "boolean") {
        fail(`${label} has invalid style option "${field}".`);
      }
    }
  }
  if (!Array.isArray(value.columns)) fail(`${label} has invalid column metadata.`);
  for (const [index, column] of value.columns.entries()) {
    if (!isRecord(column)) fail(`${label} column ${index + 1} is malformed.`);
    if (
      column.calculatedFormula !== undefined
      && typeof column.calculatedFormula !== "string"
    ) {
      fail(`${label} column ${index + 1} has an invalid calculated formula.`);
    }
    if (column.calculatedFormulaOverrides !== undefined) {
      if (!isRecord(column.calculatedFormulaOverrides)) {
        fail(`${label} column ${index + 1} has invalid formula overrides.`);
      }
      for (const override of Object.values(column.calculatedFormulaOverrides)) {
        if (override !== true) {
          fail(`${label} column ${index + 1} has invalid formula overrides.`);
        }
      }
    }
    if (column.total === undefined) continue;
    if (
      !isRecord(column.total)
      || !TABLE_TOTAL_FUNCTIONS.has(column.total.function as string)
      || (
        column.total.customFormula !== undefined
        && typeof column.total.customFormula !== "string"
      )
    ) {
      fail(`${label} column ${index + 1} has invalid total metadata.`);
    }
  }
}

function validateTablesAndNames(document: SpreadsheetDocumentState): void {
  const namedNameKeys = new Set<string>();
  for (const [storageKey, namedRange] of Object.entries(document.namedRanges)) {
    const scope = getNamedRangeScope(namedRange);
    if (!isValidNamedRangeName(namedRange.name)) {
      fail(`named range "${namedRange.name}" has an invalid name.`);
    }
    if (storageKey !== getNamedRangeStorageKey(namedRange.name, scope)) {
      fail(`named range "${namedRange.name}" has a noncanonical storage key.`);
    }
    namedNameKeys.add(normalizeNamedRangeKey(namedRange.name));
    if (scope.kind === "worksheet" && !document.sheets[scope.sheetId]) {
      fail(`named range "${namedRange.name}" has a missing worksheet scope.`);
    }
    if (
      namedRange.referenceError !== undefined
      && namedRange.referenceError !== "#REF!"
    ) {
      fail(`named range "${namedRange.name}" has an invalid reference error.`);
    }
    if (namedRange.referenceError !== "#REF!") {
      if (!document.sheets[namedRange.sheetId]) {
        fail(`named range "${namedRange.name}" targets a missing worksheet.`);
      }
      if (namedRange.refersTo === undefined) {
        requireRangeInSheet(
          document,
          namedRange.sheetId,
          namedRange,
          `named range "${namedRange.name}"`,
        );
      }
    }
    if (namedRange.refersTo !== undefined) {
      if (
        typeof namedRange.refersTo !== "string"
        || !namedRange.refersTo.trim().startsWith("=")
        || namedRange.refersTo.trim().length <= 1
      ) {
        fail(`defined name "${namedRange.name}" has an invalid formula.`);
      }
      const baseSheet = document.sheets[namedRange.sheetId];
      if (namedRange.baseCell && baseSheet) {
        const grid = gridForSheet(document, baseSheet);
        if (!isGridCoord(namedRange.baseCell, grid)) {
          fail(`defined name "${namedRange.name}" has an out-of-grid base cell.`);
        }
      }
    }
  }

  const tables = Object.values(document.tables);
  const tableNameKeys = new Set<string>();
  for (const [storageKey, table] of Object.entries(document.tables)) {
    requireCanonicalGeneratedId(table.id, "table_");
    if (storageKey !== table.id) fail(`table "${table.id}" has a noncanonical storage key.`);
    if (!isValidSpreadsheetTableName(table.name)) {
      fail(`table "${table.id}" has an invalid name.`);
    }
    const nameKey = normalizeSpreadsheetTableNameKey(table.name);
    if (tableNameKeys.has(nameKey) || namedNameKeys.has(nameKey)) {
      fail(`table "${table.id}" has a conflicting name.`);
    }
    tableNameKeys.add(nameKey);
    const bounds = requireRangeInSheet(
      document,
      table.sheetId,
      table.range,
      `table "${table.id}" range`,
    );
    validateTableColumnInvariants(table, bounds);
  }
  for (let index = 0; index < tables.length; index += 1) {
    for (let otherIndex = index + 1; otherIndex < tables.length; otherIndex += 1) {
      if (doSpreadsheetTableRangesOverlap(tables[index]!, tables[otherIndex]!)) {
        fail(`tables "${tables[index]!.id}" and "${tables[otherIndex]!.id}" overlap.`);
      }
    }
  }
}

function validateWorksheetRuleInvariants(
  document: SpreadsheetDocumentState,
  sheet: Worksheet,
): void {
  const filter = sheet.filters;
  if (filter) {
    const bounds = requireRangeInSheet(
      document,
      sheet.id,
      filter.range,
      `worksheet "${sheet.id}" filter range`,
    );
    for (const key of Object.keys(filter.criteria)) {
      const col = Number(key);
      if (
        !/^(0|[1-9]\d*)$/.test(key)
        || !Number.isSafeInteger(col)
        || col < bounds.topLeft.col
        || col > bounds.bottomRight.col
      ) {
        fail(`worksheet "${sheet.id}" filter targets an invalid column.`);
      }
    }
    if (
      filter.sort
      && (
        !Number.isSafeInteger(filter.sort.col)
        || filter.sort.col < bounds.topLeft.col
        || filter.sort.col > bounds.bottomRight.col
      )
    ) {
      fail(`worksheet "${sheet.id}" sort targets an invalid column.`);
    }
  }

  const conditionalFormatIds = new Set<string>();
  for (let index = 0; index < (sheet.conditionalFormats?.length ?? 0); index += 1) {
    const rule = sheet.conditionalFormats![index]!;
    validateConditionalFormatRule(document, sheet, rule, index, conditionalFormatIds);
  }

  const dataValidationIds = new Set<string>();
  for (const rule of sheet.dataValidationRules ?? []) {
    validateDataValidationRule(document, sheet, rule, dataValidationIds);
  }
}

function validateConditionalFormatRule(
  document: SpreadsheetDocumentState,
  sheet: Worksheet,
  rule: ConditionalFormatRule,
  index: number,
  ids: Set<string>,
): void {
  if (!rule.id.trim() || ids.has(rule.id)) {
    fail(`worksheet "${sheet.id}" has a blank or duplicate conditional-format id.`);
  }
  ids.add(rule.id);
  requireCanonicalGeneratedId(rule.id, "cf-");
  if (rule.priority !== index) {
    fail(`worksheet "${sheet.id}" conditional-format priorities are not canonical.`);
  }
  for (const range of rule.ranges) {
    requireRangeInSheet(document, sheet.id, range, `conditional format "${rule.id}" range`);
  }
  if (rule.scope) {
    const pivotTable = document.pivotTables[rule.scope.pivotTableId];
    if (
      !pivotTable
      || pivotTable.sheetId !== sheet.id
      || !pivotTable.definition.measures.some((measure) => measure.id === rule.scope!.measureId)
    ) {
      fail(`conditional format "${rule.id}" has an invalid PivotTable scope.`);
    }
  }
}

function validateDataValidationRule(
  document: SpreadsheetDocumentState,
  sheet: Worksheet,
  rule: DataValidationRule,
  ids: Set<string>,
): void {
  if (!rule.id.trim() || ids.has(rule.id)) {
    fail(`worksheet "${sheet.id}" has a blank or duplicate data-validation id.`);
  }
  ids.add(rule.id);
  requireCanonicalGeneratedId(rule.id, "dv-");
  for (const range of rule.ranges) {
    requireRangeInSheet(document, sheet.id, range, `data validation "${rule.id}" range`);
  }
  if (
    rule.condition.kind === "customFormula"
    || (
      rule.condition.kind === "number"
      && rule.condition.formulaAnchor !== undefined
    )
  ) {
    const anchor = rule.condition.formulaAnchor;
    if (!anchor || !isGridCoord(anchor, gridForSheet(document, sheet))) {
      fail(`data validation "${rule.id}" has an out-of-grid formula anchor.`);
    }
  }
  if (rule.condition.kind !== "list" || rule.condition.source.kind !== "range") return;
  const source = rule.condition.source;
  if (source.broken !== undefined) {
    if (isExactDeletedRangeDataValidationSourceBroken(source.broken)) return;
    fail(`data validation "${rule.id}" has invalid broken-source metadata.`);
  }
  requireRangeInSheet(
    document,
    source.sheetId,
    source.range,
    `data validation "${rule.id}" source range`,
  );
}

function validatePivotSources(document: SpreadsheetDocumentState): void {
  for (const [storageKey, source] of Object.entries(document.pivotSources)) {
    if (storageKey !== source.id || source.id.trim().length === 0) {
      fail(`Pivot source "${source.id}" has invalid identity metadata.`);
    }
    if (!Number.isSafeInteger(source.revision) || source.revision < 1) {
      fail(`Pivot source "${source.id}" has an invalid revision.`);
    }
    if (source.refreshPolicy !== "manual" && source.refreshPolicy !== "onSourceChange") {
      fail(`Pivot source "${source.id}" has an invalid refresh policy.`);
    }
    if (source.kind === "range") {
      const bounds = requireRangeInSheet(
        document,
        source.sheetId,
        source.range,
        `Pivot source "${source.id}" range`,
      );
      const width = bounds.bottomRight.col - bounds.topLeft.col + 1;
      const ids = new Set<string>();
      if (source.fieldIds.length !== width) {
        fail(`Pivot source "${source.id}" field count does not match its range width.`);
      }
      for (const fieldId of source.fieldIds) {
        if (typeof fieldId !== "string" || fieldId.length === 0 || ids.has(fieldId)) {
          fail(`Pivot source "${source.id}" contains a blank or duplicate field id.`);
        }
        ids.add(fieldId);
      }
    } else if (!document.tables[source.tableId]) {
      fail(`Pivot source "${source.id}" targets a missing table.`);
    }
  }
}

function validatePivotTables(document: SpreadsheetDocumentState): void {
  const names = new Set<string>();
  for (const [storageKey, pivotTable] of Object.entries(document.pivotTables)) {
    requireCanonicalGeneratedId(pivotTable.id, "pivot-table-");
    if (storageKey !== pivotTable.id) {
      fail(`PivotTable "${pivotTable.id}" has a noncanonical storage key.`);
    }
    const name = pivotTable.name.trim();
    const nameKey = name.toLocaleUpperCase();
    if (!name || names.has(nameKey)) {
      fail(`PivotTable "${pivotTable.id}" has a blank or duplicate name.`);
    }
    names.add(nameKey);
    if (!document.pivotSources[pivotTable.sourceId]) {
      fail(`PivotTable "${pivotTable.id}" targets a missing source.`);
    }
    const sheet = document.sheets[pivotTable.sheetId];
    if (!sheet || !isGridCoord(pivotTable.anchor, gridForSheet(document, sheet))) {
      fail(`PivotTable "${pivotTable.id}" has an invalid destination.`);
    }
    if (!Number.isSafeInteger(pivotTable.resultRevision) || pivotTable.resultRevision < 1) {
      fail(`PivotTable "${pivotTable.id}" has an invalid result revision.`);
    }
  }
}

function getPivotSourceFieldIds(
  document: SpreadsheetDocumentState,
  source: PivotSource,
): Set<string> {
  return new Set(
    source.kind === "range"
      ? source.fieldIds
      : document.tables[source.tableId]?.columns.map((column) => column.id) ?? [],
  );
}

function validateSlicer(
  document: SpreadsheetDocumentState,
  object: Extract<SheetObject, { kind: "slicer" }>,
): void {
  const source = document.pivotSources[object.slicer.sourceId];
  if (!source) fail(`slicer "${object.id}" targets a missing Pivot source.`);
  if (!getPivotSourceFieldIds(document, source).has(object.slicer.fieldId)) {
    fail(`slicer "${object.id}" targets a missing Pivot field.`);
  }
  const pivotTableIds = [...object.slicer.pivotTableIds];
  if (pivotTableIds.length === 0 || new Set(pivotTableIds).size !== pivotTableIds.length) {
    fail(`slicer "${object.id}" has an empty or duplicate PivotTable connection.`);
  }
  for (const pivotTableId of pivotTableIds) {
    const pivotTable = document.pivotTables[pivotTableId];
    if (!pivotTable || pivotTable.sourceId !== source.id) {
      fail(`slicer "${object.id}" has an incompatible PivotTable connection.`);
    }
  }
  if (
    object.slicer.presentation !== undefined
    && object.slicer.presentation !== "list"
    && object.slicer.presentation !== "timeline"
  ) {
    fail(`slicer "${object.id}" has an invalid presentation.`);
  }
  const level = object.slicer.timelineLevel;
  if (
    level !== undefined
    && (
      object.slicer.presentation !== "timeline"
      || !["year", "quarter", "month", "day"].includes(level)
    )
  ) {
    fail(`slicer "${object.id}" has an invalid timeline level.`);
  }
  if (
    object.slicer.selectedMemberKeys
    && new Set(object.slicer.selectedMemberKeys).size !== object.slicer.selectedMemberKeys.length
  ) {
    fail(`slicer "${object.id}" contains duplicate selected member keys.`);
  }
}

function validateChartRangeReference(
  document: SpreadsheetDocumentState,
  reference: ChartRangeReference,
  label: string,
): void {
  requireRangeInSheet(document, reference.sheetId, reference.range, label);
}

function validateChartCellReference(
  document: SpreadsheetDocumentState,
  reference: ChartCellReference,
  label: string,
): void {
  requireRangeInSheet(document, reference.sheetId, {
    start: reference.cell,
    end: reference.cell,
  }, label);
}

function validateChartDataSource(
  document: SpreadsheetDocumentState,
  object: Pick<Extract<SheetObject, { kind: "chart" }>, "chart" | "id" | "sheetId">,
  source: ChartDataSource,
): void {
  const label = `chart "${object.id}" source`;
  switch (source.kind) {
    case "range":
      requireRangeInSheet(document, source.sheetId, source.range, label);
      return;
    case "table": {
      const table = document.tables[source.tableId];
      if (!table) fail(`${label} targets a missing table.`);
      const columnIds = new Set(table.columns.map((column) => column.id));
      if (source.columnIds?.some((columnId) => !columnIds.has(columnId))) {
        fail(`${label} targets a missing table column.`);
      }
      return;
    }
    case "namedRange": {
      const namedRange = resolveNamedRange(
        document.namedRanges,
        source.name,
        object.sheetId,
        source.scope,
      );
      if (
        !namedRange
        || namedRange.referenceError === "#REF!"
        || namedRange.refersTo !== undefined
      ) {
        fail(`${label} targets an unresolved named range.`);
      }
      return;
    }
    case "pivotTableResult":
      // Ordinary charts intentionally retain unresolved PivotTable-result sources.
      if (object.chart?.pivotChart && !document.pivotTables[source.pivotTableId]) {
        fail(`PivotChart "${object.id}" targets a missing PivotTable.`);
      }
  }
}

function validateChartReferences(
  document: SpreadsheetDocumentState,
  object: Pick<Extract<SheetObject, { kind: "chart" }>, "chart" | "id" | "sheetId">,
): void {
  const chart = object.chart;
  if (!chart) return;
  if (chart.pivotChart && chart.source?.kind !== "pivotTableResult") {
    fail(`PivotChart "${object.id}" targets a missing PivotTable.`);
  }
  if (chart.source) validateChartDataSource(document, object, chart.source);
  // Persisted PivotCharts historically discard ordinary-chart range overrides.
  if (chart.pivotChart) return;
  if (chart.categorySource) {
    validateChartRangeReference(
      document,
      chart.categorySource,
      `chart "${object.id}" category source`,
    );
  }
  for (const [index, series] of (chart.series ?? []).entries()) {
    for (const [field, reference] of [
      ["values", series.valuesSource],
      ["x-values", series.xValuesSource],
      ["bubble-size", series.bubbleSizeSource],
    ] as const) {
      if (reference) {
        validateChartRangeReference(
          document,
          reference,
          `chart "${object.id}" series ${index + 1} ${field} source`,
        );
      }
    }
    if (series.nameSource) {
      validateChartCellReference(
        document,
        series.nameSource,
        `chart "${object.id}" series ${index + 1} name source`,
      );
    }
  }
  if (chart.titleOptions?.source) {
    validateChartCellReference(
      document,
      chart.titleOptions.source,
      `chart "${object.id}" title source`,
    );
  }
  for (const [axisName, axis] of [
    ["primary category", chart.axes?.primaryCategory],
    ["primary value", chart.axes?.primaryValue],
    ["secondary category", chart.axes?.secondaryCategory],
    ["secondary value", chart.axes?.secondaryValue],
  ] as const) {
    if (axis?.title?.source) {
      validateChartCellReference(
        document,
        axis.title.source,
        `chart "${object.id}" ${axisName} axis title source`,
      );
    }
  }
}

export function areChartSheetObjectReferencesValid(
  document: SpreadsheetDocumentState,
  sheetId: string,
  chart: ChartSheetObjectSpec,
): boolean {
  if (!document.sheets[sheetId]) return false;
  try {
    validateChartReferences(document, {
      chart,
      id: "candidate",
      sheetId,
    });
    return true;
  } catch {
    return false;
  }
}

function validateSheetObjects(document: SpreadsheetDocumentState): void {
  for (const [storageKey, object] of Object.entries(document.sheetObjects)) {
    requireCanonicalGeneratedId(object.id, "sheet-object-");
    if (storageKey !== object.id || !document.sheets[object.sheetId]) {
      fail(`sheet object "${object.id}" has invalid ownership metadata.`);
    }
    if (object.name.trim().length === 0) fail(`sheet object "${object.id}" has a blank name.`);
    const normalizedAnchor = normalizeSheetObjectAnchor(object.anchor);
    const sheet = document.sheets[object.sheetId]!;
    if (
      !normalizedAnchor
      || !isGridCoord(normalizedAnchor.cell, gridForSheet(document, sheet))
      || normalizedAnchor.offsetX !== object.anchor.offsetX
      || normalizedAnchor.offsetY !== object.anchor.offsetY
      || normalizedAnchor.width !== object.anchor.width
      || normalizedAnchor.height !== object.anchor.height
    ) {
      fail(`sheet object "${object.id}" has invalid anchor geometry.`);
    }
    if (!Number.isSafeInteger(object.zIndex) || object.zIndex < 0) {
      fail(`sheet object "${object.id}" has an invalid z-index.`);
    }
    if (object.kind === "chart") {
      validateChartReferences(document, object);
    } else if (object.kind === "slicer") {
      validateSlicer(document, object);
    } else if (
      object.kind === "image"
      && (
        !["image/png", "image/jpeg", "image/gif"].includes(object.image.contentType)
        || typeof object.image.data !== "string"
        || object.image.data.length === 0
      )
    ) {
      fail(`image "${object.id}" has an invalid payload.`);
    }
  }
}

function validatePivotConsumerOwnership(document: SpreadsheetDocumentState): void {
  for (const namedRange of Object.values(document.namedRanges)) {
    if (
      namedRange.referenceError !== "#REF!"
      && namedRange.source
      && !document.pivotTables[namedRange.source.pivotTableId]
    ) {
      fail(`named range "${namedRange.name}" targets a missing PivotTable owner.`);
    }
  }
  for (const pivotTable of Object.values(document.pivotTables)) {
    for (const filter of pivotTable.definition.filters) {
      if (filter.kind !== "slicerItems") continue;
      const object = document.sheetObjects[filter.slicerId];
      if (
        !object
        || object.kind !== "slicer"
        || filter.id !== `pivot-slicer-filter:${object.id}`
        || filter.fieldId !== object.slicer.fieldId
        || !object.slicer.pivotTableIds.includes(pivotTable.id)
        || object.slicer.sourceId !== pivotTable.sourceId
      ) {
        fail(`PivotTable "${pivotTable.id}" has an orphaned slicer filter.`);
      }
    }
  }
}

function requireRawIdentity(value: unknown, label: string): void {
  if (
    typeof value !== "string"
    || value.trim().length === 0
    || value !== value.trim()
  ) {
    fail(`${label} has a blank or missing id.`);
  }
}

function requireRawNonEmptyString(value: unknown, label: string): void {
  if (typeof value !== "string" || value.trim().length === 0) {
    fail(`${label} is blank or missing.`);
  }
}

function isRecord(value: unknown): value is Record<string, unknown> {
  return typeof value === "object" && value !== null && !Array.isArray(value);
}

function areStructurallyEqual(left: unknown, right: unknown): boolean {
  if (Object.is(left, right)) return true;
  if (Array.isArray(left) || Array.isArray(right)) {
    return Array.isArray(left)
      && Array.isArray(right)
      && left.length === right.length
      && left.every((value, index) => areStructurallyEqual(value, right[index]));
  }
  if (!isRecord(left) || !isRecord(right)) return false;
  const leftKeys = Object.keys(left);
  const rightKeys = Object.keys(right);
  return leftKeys.length === rightKeys.length
    && leftKeys.every((key) => (
      Object.prototype.hasOwnProperty.call(right, key)
      && areStructurallyEqual(left[key], right[key])
    ));
}

/**
 * Chart documents may omit fields whose defaults are materialized at runtime.
 * Every field that is present, however, must survive chart normalization.
 */
const CHART_OMITTED_FALSE_PATHS = new Set([
  "pivotChart",
  "source.includeTotals",
]);

function isLosslessPartialProjection(
  raw: unknown,
  normalized: unknown,
  path: readonly string[] = [],
): boolean {
  if (Object.is(raw, normalized)) return true;
  if (Array.isArray(raw) || Array.isArray(normalized)) {
    return Array.isArray(raw)
      && Array.isArray(normalized)
      && raw.length === normalized.length
      && raw.every((value, index) => (
        isLosslessPartialProjection(value, normalized[index], [...path, String(index)])
      ));
  }
  if (!isRecord(raw) || !isRecord(normalized)) return false;
  return Object.entries(raw).every(([key, value]) => {
    if (!Object.prototype.hasOwnProperty.call(normalized, key)) {
      const fieldPath = [...path, key].join(".");
      return value === undefined
        || (value === false && CHART_OMITTED_FALSE_PATHS.has(fieldPath));
    }
    return isLosslessPartialProjection(value, normalized[key], [...path, key]);
  });
}

function requireRawCoord(value: unknown, label: string): void {
  if (
    !isRecord(value)
    || !Number.isSafeInteger(value.row)
    || !Number.isSafeInteger(value.col)
    || (value.row as number) < 0
    || (value.col as number) < 0
  ) {
    fail(`${label} has an invalid coordinate.`);
  }
}

function requireRawRanges(value: unknown, label: string): number {
  if (!Array.isArray(value)) fail(`${label} has invalid ranges.`);
  for (const [index, range] of value.entries()) {
    if (!isRecord(range)) fail(`${label} range ${index + 1} is malformed.`);
    requireRawCoord(range.start, `${label} range ${index + 1} start`);
    requireRawCoord(range.end, `${label} range ${index + 1} end`);
  }
  return value.length;
}

function canonicalizeRawRanges(value: unknown): SelectionRange[] {
  return (value as SelectionRange[]).map((range) => {
    const bounds = normalizeBounds(range);
    return {
      start: { ...bounds.topLeft },
      end: { ...bounds.bottomRight },
    };
  });
}

const BORDER_LINE_STYLES = new Set(["solid", "dotted", "dashed", "double"]);

function isRawBorderStyle(value: unknown): value is BorderStyle {
  return isRecord(value)
    && typeof value.color === "string"
    && value.color.trim().length > 0
    && Number.isSafeInteger(value.width)
    && (value.width as number) >= 1
    && typeof value.lineStyle === "string"
    && BORDER_LINE_STYLES.has(value.lineStyle);
}

function validateRawBorderContribution(
  contribution: unknown,
  label: string,
): void {
  if (!isRecord(contribution)) fail(`${label} is malformed.`);
  // Pre-contribution documents stored the style directly at an owner.
  if ("color" in contribution) {
    if (!isRawBorderStyle(contribution)) fail(`${label} has an invalid legacy style.`);
    return;
  }
  if (
    !isRawBorderStyle(contribution.style)
    || !Number.isSafeInteger(contribution.order)
    || (contribution.order as number) < 0
    || (contribution.order as number) >= Number.MAX_SAFE_INTEGER
  ) {
    fail(`${label} has invalid durable contribution metadata.`);
  }
}

function validateRawBorderEdges(sheetId: string, value: unknown): void {
  // Missing stores are retained for pre-border native documents and become empty.
  if (value === undefined) return;
  if (!isRecord(value)) fail(`worksheet "${sheetId}" has an invalid border-edge store.`);
  for (const [key, edge] of Object.entries(value)) {
    if (!isRecord(edge)) fail(`worksheet "${sheetId}" border "${key}" is malformed.`);
    // Pre-contribution documents stored one shared style for the edge.
    if ("color" in edge) {
      if (!isRawBorderStyle(edge)) {
        fail(`worksheet "${sheetId}" border "${key}" has an invalid legacy style.`);
      }
      continue;
    }
    if (edge.start === undefined && edge.end === undefined) {
      fail(`worksheet "${sheetId}" border "${key}" has no contribution.`);
    }
    if (edge.start !== undefined) {
      validateRawBorderContribution(
        edge.start,
        `worksheet "${sheetId}" border "${key}" start contribution`,
      );
    }
    if (edge.end !== undefined) {
      validateRawBorderContribution(
        edge.end,
        `worksheet "${sheetId}" border "${key}" end contribution`,
      );
    }
  }
}

function validateRawConditionalFormatRule(
  sheetId: string,
  value: unknown,
  index: number,
  options: ConditionalFormatNormalizationOptions,
): void {
  if (!isRecord(value)) fail(`worksheet "${sheetId}" conditional format is malformed.`);
  requireRawIdentity(value.id, `worksheet "${sheetId}" conditional format`);
  const rangeCount = requireRawRanges(
    value.ranges,
    `worksheet "${sheetId}" conditional format "${String(value.id)}"`,
  );
  if (!Number.isSafeInteger(value.priority) || value.priority !== index) {
    fail(`worksheet "${sheetId}" conditional-format priorities are not canonical.`);
  }
  if (value.stopIfTrue !== undefined && typeof value.stopIfTrue !== "boolean") {
    fail(`worksheet "${sheetId}" conditional format "${String(value.id)}" has invalid stop metadata.`);
  }
  let normalized: ConditionalFormatRule | null = null;
  try {
    normalized = normalizeConditionalFormatRule(
      value as unknown as ConditionalFormatRule,
      index,
      options,
    );
  } catch {
    // Converted to a stable construction error below.
  }
  const comparable: Record<string, unknown> = {
    ...value,
    ranges: canonicalizeRawRanges(value.ranges),
  };
  if (comparable.stopIfTrue === false) delete comparable.stopIfTrue;
  if (!normalized || normalized.ranges.length !== rangeCount || !areStructurallyEqual(
    normalized,
    comparable,
  )) {
    fail(`worksheet "${sheetId}" conditional format "${String(value.id)}" is malformed.`);
  }
}

function requireCanonicalLiteralListValues(value: unknown, label: string): string[] {
  if (!Array.isArray(value) || value.length === 0) {
    fail(`${label} has invalid literal values.`);
  }
  const seen = new Set<string>();
  for (const item of value) {
    if (typeof item !== "string" || item.trim().length === 0) {
      fail(`${label} has invalid literal values.`);
    }
    const key = item.trim().toLocaleLowerCase();
    if (seen.has(key)) fail(`${label} has duplicate literal values.`);
    seen.add(key);
  }
  return value as string[];
}

function canonicalizeRawDataValidationOperand(value: unknown): unknown {
  return typeof value === "number"
    ? { kind: "literal", value }
    : value;
}

function canonicalizeRawDataValidationCondition(
  condition: Record<string, unknown>,
  label: string,
): Record<string, unknown> {
  if (condition.kind === "list") {
    if (condition.source === undefined) {
      const values = requireCanonicalLiteralListValues(condition.values, label);
      return {
        kind: "list",
        source: { kind: "literal", values: [...values] },
        values: [...values],
      };
    }
    const source = condition.source as Record<string, unknown>;
    if (source.kind !== "literal") return { ...condition };
    const values = requireCanonicalLiteralListValues(source.values, label);
    if (
      condition.values !== undefined
      && !areStructurallyEqual(condition.values, values)
    ) fail(`${label} has conflicting literal values.`);
    return {
      ...condition,
      source: { ...source, values: [...values] },
      values: [...values],
    };
  }
  if (condition.kind !== "number") return { ...condition };
  return {
    ...condition,
    operand: canonicalizeRawDataValidationOperand(condition.operand),
    ...(condition.operand2 !== undefined
      ? { operand2: canonicalizeRawDataValidationOperand(condition.operand2) }
      : {}),
  };
}

function validateRawDataValidationCondition(
  condition: unknown,
  label: string,
): void {
  if (!isRecord(condition)) fail(`${label} has a malformed condition.`);
  if (
    condition.kind !== "list"
    && condition.kind !== "boolean"
    && condition.kind !== "number"
    && condition.kind !== "customFormula"
  ) {
    fail(`${label} has an unsupported condition.`);
  }
  if (condition.formulaAnchor !== undefined) {
    requireRawCoord(condition.formulaAnchor, `${label} formula anchor`);
  }
  if (condition.kind !== "list") return;
  if (condition.source === undefined) {
    requireCanonicalLiteralListValues(condition.values, label);
    return;
  }
  if (!isRecord(condition.source)) fail(`${label} has a malformed list source.`);
  const source = condition.source;
  if (source.kind === "literal") {
    requireCanonicalLiteralListValues(source.values, label);
    return;
  }
  if (source.kind === "namedRange") {
    if (
      typeof source.name !== "string"
      || source.name.trim().length === 0
      || source.name !== source.name.trim()
    ) fail(`${label} has an invalid named-range source.`);
    return;
  }
  if (source.kind !== "range") fail(`${label} has an unsupported list source.`);
  if (
    typeof source.sheetId !== "string"
    || source.sheetId.trim().length === 0
    || source.sheetId !== source.sheetId.trim()
  ) fail(`${label} has an invalid worksheet source.`);
  requireRawRanges([source.range], `${label} source`);
  if (
    source.broken !== undefined
    && !isExactDeletedRangeDataValidationSourceBroken(source.broken)
  ) fail(`${label} has invalid broken-source metadata.`);
}

function validateRawDataValidationRule(
  sheetId: string,
  value: unknown,
): void {
  if (!isRecord(value)) fail(`worksheet "${sheetId}" data validation is malformed.`);
  requireRawIdentity(value.id, `worksheet "${sheetId}" data validation`);
  const label = `worksheet "${sheetId}" data validation "${String(value.id)}"`;
  const rangeCount = requireRawRanges(value.ranges, label);
  validateRawDataValidationCondition(value.condition, label);
  if (
    value.invalidBehavior !== undefined
    && value.invalidBehavior !== "allow"
    && value.invalidBehavior !== "warn"
    && value.invalidBehavior !== "reject"
  ) fail(`${label} has an invalid behavior.`);
  if (value.allowBlank !== undefined && typeof value.allowBlank !== "boolean") {
    fail(`${label} has invalid blank-cell metadata.`);
  }
  if (
    value.presentation !== undefined
    && (!isRecord(value.presentation) || value.presentation.kind !== "checkbox")
  ) fail(`${label} has an invalid presentation.`);
  let normalized: DataValidationRule | null = null;
  try {
    normalized = normalizeDataValidationRule(
      value as unknown as DataValidationRule,
      value.id as string,
    );
  } catch {
    // Converted to a stable construction error below.
  }
  if (
    !normalized
    || normalized.ranges.length !== rangeCount
  ) fail(`${label} is malformed.`);
  const comparable = {
    ...value,
    ranges: (value.ranges as SelectionRange[]).map((range) => {
      const bounds = normalizeBounds(range);
      return {
        start: { ...bounds.topLeft },
        end: { ...bounds.bottomRight },
      };
    }),
    condition: canonicalizeRawDataValidationCondition(
      value.condition as Record<string, unknown>,
      label,
    ),
    invalidBehavior: value.invalidBehavior ?? "reject",
    allowBlank: value.allowBlank ?? true,
  };
  if (!areStructurallyEqual(normalized, comparable)) fail(`${label} is malformed.`);
}

function validateRawPivotSource(storageKey: string, value: unknown): void {
  if (!isRecord(value)) fail(`Pivot source "${storageKey}" is malformed.`);
  requireRawIdentity(value.id, `Pivot source "${storageKey}"`);
  if (value.id !== storageKey) {
    fail(`Pivot source "${storageKey}" has invalid identity metadata.`);
  }
  if (!Number.isSafeInteger(value.revision) || (value.revision as number) < 1) {
    fail(`Pivot source "${storageKey}" has an invalid revision.`);
  }
  // Missing refresh policy is the documented pre-policy representation.
  if (
    value.refreshPolicy !== undefined
    && value.refreshPolicy !== "manual"
    && value.refreshPolicy !== "onSourceChange"
  ) fail(`Pivot source "${storageKey}" has an invalid refresh policy.`);

  if (value.kind === "range") {
    requireRawIdentity(value.sheetId, `Pivot source "${storageKey}" worksheet`);
    requireRawRanges([value.range], `Pivot source "${storageKey}"`);
    if (!Array.isArray(value.fieldIds) || value.fieldIds.length === 0) {
      fail(`Pivot source "${storageKey}" has invalid field metadata.`);
    }
    const fieldIds = new Set<string>();
    for (const fieldId of value.fieldIds) {
      requireRawIdentity(fieldId, `Pivot source "${storageKey}" field`);
      if (fieldIds.has(fieldId)) {
        fail(`Pivot source "${storageKey}" contains duplicate field ids.`);
      }
      fieldIds.add(fieldId);
    }
    return;
  }
  if (value.kind === "table") {
    requireRawIdentity(value.tableId, `Pivot source "${storageKey}" table`);
    return;
  }
  fail(`Pivot source "${storageKey}" has an unsupported kind.`);
}

function validateRawPivotTable(
  document: WorkbookDocument,
  storageKey: string,
  value: unknown,
): void {
  if (!isRecord(value)) fail(`PivotTable "${storageKey}" is malformed.`);
  requireRawIdentity(value.id, `PivotTable "${storageKey}"`);
  if (value.id !== storageKey) {
    fail(`PivotTable "${storageKey}" has invalid identity metadata.`);
  }
  requireRawNonEmptyString(value.name, `PivotTable "${storageKey}" name`);
  requireRawIdentity(value.sourceId, `PivotTable "${storageKey}" source`);
  requireRawIdentity(value.sheetId, `PivotTable "${storageKey}" worksheet`);
  requireRawCoord(value.anchor, `PivotTable "${storageKey}" anchor`);
  if (
    !Number.isSafeInteger(value.resultRevision)
    || (value.resultRevision as number) < 1
  ) fail(`PivotTable "${storageKey}" has an invalid result revision.`);
  if (!isRecord(value.definition)) {
    fail(`PivotTable "${storageKey}" has a malformed definition.`);
  }
  if (value.definition.schemaVersion !== PIVOT_DEFINITION_SCHEMA_VERSION) {
    fail(`PivotTable "${storageKey}" has an unsupported definition version.`);
  }
  let canonicalDefinition: PersistedPivotDefinition | null = null;
  try {
    canonicalDefinition = createPersistedPivotDefinition(
      value.definition as unknown as PersistedPivotDefinition,
    );
  } catch {
    // Converted to a stable construction error below.
  }
  if (!canonicalDefinition || !areStructurallyEqual(
    canonicalDefinition,
    value.definition,
  )) fail(`PivotTable "${storageKey}" has malformed definition metadata.`);
  const source = document.pivotSources?.[value.sourceId as string];
  const fields = source?.kind === "range"
    ? source.fieldIds.map((id) => ({ id, name: id }))
    : source?.kind === "table"
      ? (document.tables?.[source.tableId]?.columns ?? []).map((column) => ({
          id: column.id,
          name: column.name,
        }))
      : [];
  try {
    validatePivotDefinition(
      fields,
      value.definition as unknown as PivotDefinition,
      numberBackend,
    );
  } catch {
    fail(`PivotTable "${storageKey}" has invalid typed definition metadata.`);
  }
}

const CHART_TYPES = new Set([
  "column",
  "bar",
  "line",
  "area",
  "pie",
  "doughnut",
  "scatter",
  "bubble",
]);

const CHART_BOOLEAN_FIELDS = [
  "dataLabels",
  "pivotChart",
  "showCategoryAxis",
  "showGridlines",
  "showLegend",
  "showTitle",
  "showValueAxis",
] as const;

function validateRawChartSpec(value: unknown, label: string): void {
  if (!isRecord(value)) fail(`${label} has a malformed chart payload.`);
  if (value.type !== undefined && !CHART_TYPES.has(value.type as string)) {
    fail(`${label} has an invalid chart type.`);
  }
  for (const field of CHART_BOOLEAN_FIELDS) {
    if (value[field] !== undefined && typeof value[field] !== "boolean") {
      fail(`${label} has invalid chart ${field} metadata.`);
    }
  }
  const validationValue = value.pivotChart === true
    ? {
        ...value,
        // Persisted PivotCharts historically ignored ordinary-chart range
        // overrides because their data ownership is the PivotTable result.
        categorySource: undefined,
        ...(Array.isArray(value.series)
          ? {
              series: value.series.map((candidate) => {
                if (!isRecord(candidate)) return candidate;
                const {
                  bubbleSizeSource: _bubbleSizeSource,
                  nameSource: _nameSource,
                  valuesSource: _valuesSource,
                  xValuesSource: _xValuesSource,
                  ...presentation
                } = candidate;
                return presentation;
              }),
            }
          : {}),
      }
    : value;
  if (isRecord(validationValue) && validationValue.categorySource === undefined) {
    delete validationValue.categorySource;
  }
  let normalized: ChartSheetObjectSpec | null = null;
  try {
    normalized = normalizeChartSpec(validationValue as unknown as ChartSheetObjectSpec);
  } catch {
    // Converted to a stable construction error below.
  }
  if (!normalized || !isLosslessPartialProjection(validationValue, normalized)) {
    fail(`${label} has a malformed chart payload.`);
  }
  if (
    value.pivotChart === true
    && (!isRecord(value.source) || value.source.kind !== "pivotTableResult")
  ) fail(`${label} claims PivotChart ownership without a PivotTable source.`);
}

function validateRawSheetObject(storageKey: string, value: unknown): void {
  if (!isRecord(value)) fail(`sheet object "${storageKey}" is malformed.`);
  requireRawIdentity(value.id, `sheet object "${storageKey}"`);
  if (value.id !== storageKey) {
    fail(`sheet object "${storageKey}" has invalid identity metadata.`);
  }
  requireRawNonEmptyString(value.name, `sheet object "${storageKey}" name`);
  requireRawIdentity(value.sheetId, `sheet object "${storageKey}" worksheet`);
  if (!isRecord(value.anchor)) fail(`sheet object "${storageKey}" has a malformed anchor.`);
  requireRawCoord(value.anchor.cell, `sheet object "${storageKey}" anchor`);
  for (const field of ["offsetX", "offsetY", "width", "height"] as const) {
    if (!Number.isSafeInteger(value.anchor[field])) {
      fail(`sheet object "${storageKey}" has invalid anchor geometry.`);
    }
  }
  if (
    (value.anchor.width as number) < 24
    || (value.anchor.height as number) < 24
    || !Number.isSafeInteger(value.zIndex)
    || (value.zIndex as number) < 0
  ) fail(`sheet object "${storageKey}" has invalid geometry metadata.`);

  if (value.kind === "chart") {
    if (value.chart !== undefined) {
      validateRawChartSpec(value.chart, `sheet object "${storageKey}"`);
    }
    return;
  }
  if (value.kind === "slicer") {
    if (!isRecord(value.slicer)) {
      fail(`sheet object "${storageKey}" has a malformed slicer payload.`);
    }
    requireRawIdentity(
      value.slicer.sourceId,
      `sheet object "${storageKey}" slicer source`,
    );
    requireRawIdentity(
      value.slicer.fieldId,
      `sheet object "${storageKey}" slicer field`,
    );
    if (
      !Array.isArray(value.slicer.pivotTableIds)
      || value.slicer.pivotTableIds.length === 0
    ) {
      fail(`sheet object "${storageKey}" has invalid slicer PivotTable metadata.`);
    }
    for (const pivotTableId of value.slicer.pivotTableIds) {
      requireRawIdentity(
        pivotTableId,
        `sheet object "${storageKey}" slicer PivotTable`,
      );
    }
    if (value.slicer.selectedMemberKeys !== undefined) {
      if (!Array.isArray(value.slicer.selectedMemberKeys)) {
        fail(`sheet object "${storageKey}" has invalid slicer member metadata.`);
      }
      for (const memberKey of value.slicer.selectedMemberKeys) {
        if (typeof memberKey !== "string") {
          fail(`sheet object "${storageKey}" has invalid slicer member metadata.`);
        }
      }
    }
    if (
      value.slicer.presentation !== undefined
      && value.slicer.presentation !== "list"
      && value.slicer.presentation !== "timeline"
    ) {
      fail(`sheet object "${storageKey}" has invalid slicer presentation metadata.`);
    }
    if (
      value.slicer.timelineLevel !== undefined
      && !["year", "quarter", "month", "day"].includes(
        value.slicer.timelineLevel as string,
      )
    ) {
      fail(`sheet object "${storageKey}" has invalid slicer timeline metadata.`);
    }
    return;
  }
  if (value.kind === "image") {
    if (!isRecord(value.image)) {
      fail(`sheet object "${storageKey}" has a malformed image payload.`);
    }
    return;
  }
  fail(`sheet object "${storageKey}" has an unsupported kind.`);
}

function validateRawNamedRangeScope(
  storageKey: string,
  value: unknown,
): void {
  if (!isRecord(value)) fail(`named range "${storageKey}" is malformed.`);
  if (value.scope === undefined) return;
  if (!isRecord(value.scope)) {
    fail(`named range "${storageKey}" has malformed scope metadata.`);
  }
  const keys = Object.keys(value.scope);
  if (value.scope.kind === "workbook") {
    if (keys.length !== 1 || keys[0] !== "kind") {
      fail(`named range "${storageKey}" has malformed workbook scope metadata.`);
    }
    return;
  }
  if (value.scope.kind === "worksheet") {
    if (
      keys.length !== 2
      || !keys.includes("kind")
      || !keys.includes("sheetId")
    ) {
      fail(`named range "${storageKey}" has malformed worksheet scope metadata.`);
    }
    requireRawIdentity(
      value.scope.sheetId,
      `named range "${storageKey}" worksheet scope`,
    );
    return;
  }
  fail(`named range "${storageKey}" has unsupported scope metadata.`);
}

/** Validates durable metadata that canonicalization is allowed to preserve, never repair. */
export function validateRawWorkbookDocumentIdentities(
  document: WorkbookDocument,
  options: ConditionalFormatNormalizationOptions = {},
): void {
  for (const [sheetId, sheet] of Object.entries(document.sheets ?? {})) {
    requireRawIdentity(sheetId, "worksheet storage entry");
    requireRawIdentity(sheet?.id, `worksheet "${sheetId}"`);
    validateRawBorderEdges(sheetId, sheet?.borderEdges);
    if (sheet?.conditionalFormats !== undefined && !Array.isArray(sheet.conditionalFormats)) {
      fail(`worksheet "${sheetId}" has an invalid conditional-format store.`);
    }
    for (const [index, rule] of (sheet?.conditionalFormats ?? []).entries()) {
      validateRawConditionalFormatRule(sheetId, rule, index, options);
    }
    if (sheet?.dataValidationRules !== undefined && !Array.isArray(sheet.dataValidationRules)) {
      fail(`worksheet "${sheetId}" has an invalid data-validation store.`);
    }
    for (const rule of sheet?.dataValidationRules ?? []) {
      validateRawDataValidationRule(sheetId, rule);
    }
  }

  for (const [storageKey, table] of Object.entries(document.tables ?? {})) {
    requireRawIdentity(storageKey, "table storage entry");
    requireRawIdentity(table?.id, `table "${storageKey}"`);
    validateSpreadsheetTableFields(table, `table "${storageKey}"`);
  }
  for (const [storageKey, namedRange] of Object.entries(document.namedRanges ?? {})) {
    validateRawNamedRangeScope(storageKey, namedRange);
  }
  for (const [storageKey, pivotSource] of Object.entries(document.pivotSources ?? {})) {
    validateRawPivotSource(storageKey, pivotSource);
  }
  for (const [storageKey, pivotTable] of Object.entries(document.pivotTables ?? {})) {
    validateRawPivotTable(document, storageKey, pivotTable);
  }
  for (const [storageKey, object] of Object.entries(document.sheetObjects ?? {})) {
    validateRawSheetObject(storageKey, object);
  }
}

/** Validates the canonical, format-neutral state produced for a new runtime. */
export function validateWorkbookDocumentInvariants(
  document: SpreadsheetDocumentState,
): void {
  for (const sheetId of document.sheetOrder) {
    requireCanonicalGeneratedId(sheetId, "sheet_");
    const sheet = document.sheets[sheetId]!;
    validateMergeAndBorderInvariants(document, sheet);
  }
  validateTablesAndNames(document);
  validatePivotSources(document);
  validatePivotTables(document);
  for (const sheet of Object.values(document.sheets)) {
    validateWorksheetRuleInvariants(document, sheet);
  }
  validateSheetObjects(document);
  validatePivotConsumerOwnership(document);
}

/** Raw named-range store validation that must run before canonical rekeying. */
export function validateNamedRangeStoreEntry(
  storageKey: string,
  namedRange: NamedRange,
  sheets: Readonly<Record<string, Worksheet>>,
): void {
  if (!isValidNamedRangeName(namedRange.name)) {
    fail(`named range "${namedRange.name}" has an invalid name.`);
  }
  const scope = getNamedRangeScope(namedRange);
  if (storageKey !== getNamedRangeStorageKey(namedRange.name, scope)) {
    fail(`named range "${namedRange.name}" has a noncanonical storage key.`);
  }
  if (
    namedRange.referenceError !== undefined
    && namedRange.referenceError !== "#REF!"
  ) {
    fail(`named range "${namedRange.name}" has an invalid reference error.`);
  }
  if (namedRange.referenceError !== "#REF!" && !sheets[namedRange.sheetId]) {
    fail(`named range "${namedRange.name}" targets a missing worksheet.`);
  }
  if (scope.kind === "worksheet" && !sheets[scope.sheetId]) {
    fail(`named range "${namedRange.name}" has a missing worksheet scope.`);
  }
}
