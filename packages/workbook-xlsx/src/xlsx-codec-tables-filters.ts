import {resolveAuthoredCellFormat} from "@msheet/core/axis-formats";
import {matchesWorksheetFilterCriterion} from "@msheet/core/worksheet-filters";
import type {RectBounds} from "@msheet/core/bounds";
import {isNumericValue, numericToApproxNumber, numberBackend} from "@msheet/core/numeric";
import {resolveColor, resolvedColorHex, type ColorTheme} from "@msheet/core/colors";
import type {XlsxBridgeDocument, XlsxBridgeTable, XlsxFilterLoss, XlsxFilterLossKind} from "./xlsx-bridge-document";
import {fixedTableStyleName, isFixedTableStyle} from "./xlsx-table-style";
import { cellKey, colToLetter } from "@msheet/core/cell-address";
import {
  isValidSpreadsheetTableName,
  getSpreadsheetTableDataBodyBounds,
  normalizeSpreadsheetTableStyleOptions,
} from "@msheet/core/tables";
import type {
  SpreadsheetTable,
  CellData,
  SpreadsheetTableColumn,
  Worksheet,
  WorksheetFilter,
  WorksheetFilterCriterion,
  WorksheetFilterLeafCriterion,
  WorksheetFilterSort,
  WorksheetFilterValue,
} from "@msheet/core/types";
import { getCellTemporalKind, inferTemporalInputKindFromDisplayFormat } from "@msheet/formula";
import {
  XlsxWorkbookFormatError,
  type XlsxCoreAutoFilterRecord,
  type XlsxCoreDateSystem,
  type XlsxCoreCustomFilterRecord,
  type XlsxCoreFilterCriterionRecord,
  type XlsxCoreConcreteStyleRecord,
  type XlsxCoreTableRecord,
  type XlsxCoreWorkbookRecord,
  type XlsxCoreWorksheetRecord,
} from "@msheet/xlsx";
import { CoreDifferentialStyleRegistry, normalizeExcelSerial } from "./xlsx-codec-cells-styles";
import { WarningBag, XlsxNameSet } from "./xlsx-codec-shared";

export function createHiddenInFilePredicate(rows: XlsxCoreWorksheetRecord["rows"]): (row: number) => boolean {
  const hiddenInFile = new Set(rows.filter(row => row.hidden).map(row => row.index));
  return row => hiddenInFile.has(row);
}

function* filterBodyCells(sheet: Worksheet, body: RectBounds | null, col: number, excludeDates = false): Generator<CellData | undefined> {
  for (let row = body?.topLeft.row ?? 1; row <= (body?.bottomRight.row ?? 0); row += 1) {
    const cell = sheet.cells[cellKey(row, col)];
    const number = filterCellNumber(cell);
    if (excludeDates && cell && number !== null) {
      const temporalKind = getCellTemporalKind({...cell, value: numberBackend.fromNumber(number),
        format: resolveAuthoredCellFormat(cell.format, sheet.rowFormats, sheet.columnFormats, row, col)});
      if (temporalKind === "date" || temporalKind === "date-time") continue;
    }
    yield cell;
  }
}

function filterCellNumber(cell: CellData | undefined): number | null {
  return typeof cell?.value === "number" ? cell.value : isNumericValue(cell?.value) ? numericToApproxNumber(cell.value) : null;
}

/** Raw filter text supplies the precision; display formatting is deliberately not evaluated. */
function hasRoundedFilterValue(raw: string, value: number, sheet: Worksheet, body: RectBounds | null, col: number, excludeDates: boolean): boolean {
  const [mantissa, exponent = "0"] = raw.toLowerCase().split("e");
  const decimals = Math.max(0, (mantissa.split(".")[1]?.length ?? 0) - Number(exponent));
  for (const cell of filterBodyCells(sheet, body, col, excludeDates)) {
    const number = filterCellNumber(cell);
    if (number !== null && number !== value && Number(number.toFixed(Math.min(decimals, 100))) === value) return true;
  }
  return false;
}

function inferWorksheetFilterValue(
  raw: string,
  sheet: Worksheet,
  body: RectBounds | null,
  col: number,
  losses: Set<XlsxFilterLossKind>,
  excludeDates = false,
): WorksheetFilterValue | undefined {
  const numeric = Number(raw);
  if (raw.trim() !== "" && Number.isFinite(numeric) && hasRoundedFilterValue(raw, numeric, sheet, body, col, excludeDates)) {
    losses.add("roundedValue");
    return undefined;
  }
  let uncachedFormula = false;
  for (const cell of filterBodyCells(sheet, body, col, excludeDates)) {
    if (!cell) continue;
    if (typeof cell.value === "string" && matchesWorksheetFilterCriterion(cell, {type: "equals", value: raw})) return cell.value;
    if (cell.source?.kind === "formula" && cell.value === null) uncachedFormula = true;
  }
  const inferred = /^(?:true|false)$/i.test(raw) ? raw.toLowerCase() === "true"
    : raw.trim() !== "" && Number.isFinite(numeric) ? numeric : raw;
  for (const cell of filterBodyCells(sheet, body, col, excludeDates)) {
    if (matchesWorksheetFilterCriterion(cell, {type: "equals", value: inferred})) return inferred;
  }
  losses.add(uncachedFormula ? "unverifiedValue" : "unmatchedValue");
  return undefined;
}


function worksheetFilterColumnIsDate(
  sheet: Worksheet,
  body: RectBounds | null,
  col: number,
): boolean {
  for (let row = body?.topLeft.row ?? 1; row <= (body?.bottomRight.row ?? 0); row += 1) {
    const cell = sheet.cells[cellKey(row, col)];
    const displayFormat = cell?.format?.displayFormat;
    const numericValue = typeof cell?.value === "number" ? cell.value : Number(cell?.input ?? 0);
    if (
      displayFormat
      && inferTemporalInputKindFromDisplayFormat(
        displayFormat,
        Number.isFinite(numericValue) ? numericValue : 0,
      ) === "date"
    ) {
      return true;
    }
  }
  return false;
}


function parseExcelWildcardPattern(raw: string): {
  value: string;
  leading: boolean;
  trailing: boolean;
} | null {
  let value = "";
  let escaped = false;
  const stars: number[] = [];
  for (let index = 0; index < raw.length; index += 1) {
    const character = raw[index]!;
    if (escaped) {
      value += character;
      escaped = false;
      continue;
    }
    if (character === "~") {
      escaped = true;
      continue;
    }
    if (character === "?") return null;
    if (character === "*") {
      stars.push(value.length);
      continue;
    }
    value += character;
  }
  if (escaped) value += "~";
  const leading = stars[0] === 0;
  const trailing = stars[stars.length - 1] === value.length;
  if (stars.some((position) => position !== 0 && position !== value.length)) return null;
  return { value, leading, trailing };
}


function coreCustomFilterToState(
  filter: XlsxCoreCustomFilterRecord,
  sheet: Worksheet,
  body: RectBounds | null,
  col: number,
  dateSystem: XlsxCoreDateSystem,
  losses: Set<XlsxFilterLossKind>,
): WorksheetFilterLeafCriterion | null {
  const { operator, value: raw } = filter;
  const date = worksheetFilterColumnIsDate(sheet, body, col);
  for (const cell of filterBodyCells(sheet, body, col)) {
    const value = filterCellNumber(cell);
    if (date && value !== null && !Number.isInteger(value)) {
      losses.add("unsupportedComparison");
      return null;
    }
    if (dateSystem === "1904" && raw.trim() !== "" && Number.isFinite(Number(raw))
      && cell?.format?.displayFormat
      && inferTemporalInputKindFromDisplayFormat(cell.format.displayFormat, value ?? 0) === "date-time") {
      losses.add("unsupportedComparison");
      return null;
    }
  }
  if (operator === "equal" || operator === "notEqual") {
    if (raw === "") return { type: operator === "equal" ? "blank" : "nonBlank" };
    const wildcard = parseExcelWildcardPattern(raw);
    if (!wildcard) return null;
    const type = wildcard.leading && wildcard.trailing
      ? operator === "equal" ? "contains" : "notContains"
      : wildcard.leading
        ? operator === "equal" ? "endsWith" : "notEndsWith"
        : wildcard.trailing
          ? operator === "equal" ? "beginsWith" : "notBeginsWith"
          : operator === "equal" ? "equals" : "notEquals";
    const inferredValue = wildcard.leading || wildcard.trailing
      ? wildcard.value
      : inferWorksheetFilterValue(date && wildcard.value.trim() !== "" && Number.isFinite(Number(wildcard.value))
        ? String(normalizeExcelSerial(Number(wildcard.value), dateSystem)) : wildcard.value, sheet, body, col, losses);
    if (inferredValue === undefined) return null;
    if (
      !wildcard.leading
      && !wildcard.trailing
      && typeof inferredValue === "number"
      && date
    ) {
      return {
        type: operator === "equal" ? "dateEquals" : "dateNotEquals",
        value: inferredValue,
      };
    }
    return {
      type,
      value: inferredValue,
    };
  }
  const value = date ? normalizeExcelSerial(Number(raw), dateSystem) : Number(raw);
  if (!Number.isFinite(value)) return null;
  // Runtime date predicates compare whole days; fractional or imprecise serial
  // thresholds would change Excel's numeric comparison.
  if (date && (!Number.isSafeInteger(Number(raw)) || !Number.isSafeInteger(value))) return null;
  const type = date
    ? ({
        greaterThan: "dateAfter",
        greaterThanOrEqual: "dateOnOrAfter",
        lessThan: "dateBefore",
        lessThanOrEqual: "dateOnOrBefore",
      } as const)[operator]
    : ({
        greaterThan: "greaterThan",
        greaterThanOrEqual: "greaterThanOrEqual",
        lessThan: "lessThan",
        lessThanOrEqual: "lessThanOrEqual",
      } as const)[operator];
  return type ? { type, value } : null;
}


function coreFilterCriterionToState(
  criterion: XlsxCoreFilterCriterionRecord,
  sheet: Worksheet,
  body: RectBounds | null,
  col: number,
  differentialStyles: readonly XlsxCoreConcreteStyleRecord[],
  losses: Set<XlsxFilterLossKind>,
  dateSystem: XlsxCoreDateSystem,
  colorTheme?: ColorTheme,
): WorksheetFilterCriterion | null {
  const valueMatched = criterion.kind === "values" || criterion.kind === "custom" && criterion.criteria.some(entry =>
    (entry.operator === "equal" || entry.operator === "notEqual") && entry.value.trim() !== "" && Number.isFinite(Number(entry.value)));
  if (valueMatched) {
    // A literal match cannot rule out rounded matches in uncached formula results.
    for (const cell of filterBodyCells(sheet, body, col)) {
      if (cell?.source?.kind === "formula" && (cell.value === null
        // A 1904 cache is normalized, but runtime recalculation uses 1900 serials.
        || criterion.kind === "values" && criterion.dateGroups && dateSystem === "1904")) {
        losses.add(cell.value === null ? "unverifiedValue" : "epochFormula");
        return null;
      }
    }
  }
  if (criterion.kind === "values") {
    const values = criterion.values.map(value => inferWorksheetFilterValue(value, sheet, body, col, losses, !!criterion.dateGroups));
    if (values.some(value => value === undefined)) return null;
    // The reader validates the ECMA fields; msheet's only narrower limit is year 1900.
    if (criterion.dateGroups?.some(group => group.year < 1900)) {
      losses.add("dateGroup");
      return null;
    }
    return {
      type: "oneOf",
      values: values as WorksheetFilterValue[],
      ...(criterion.includeBlank ? { includeBlank: true } : {}),
      ...(criterion.dateGroups ? {dateGroups: criterion.dateGroups.map(group => ({...group}))} : {}),
    };
  }
  if (criterion.kind === "color") {
    const style = differentialStyles[criterion.differentialStyleIndex];
    if (!style) {
      losses.add("missingDxf");
      return null;
    }
    const color = criterion.target === "fill" ? style.fillColor : style.font?.color;
    const mapped: WorksheetFilterLeafCriterion = {
      type: "color",
      target: criterion.target === "fill" ? "bgColor" : "textColor",
      ...(color ? { color } : {}),
    };
    for (const cell of filterBodyCells(sheet, body, col)) {
      const cellColor = cell?.format?.[mapped.target];
      const resolved = cell && cellColor !== undefined
        ? {...cell, format: {...cell.format, [mapped.target]: resolvedColorHex(resolveColor(cellColor, colorTheme))}} : cell;
      if (matchesWorksheetFilterCriterion(resolved, mapped)) return mapped;
    }
    losses.add("unmatchedColor");
    return null;
  }
  const leaves = criterion.criteria.map((entry) => {
    const leafLosses = new Set<XlsxFilterLossKind>();
    const leaf = coreCustomFilterToState(entry, sheet, body, col, dateSystem, leafLosses);
    if (!leaf && !leafLosses.size) {
      const equality = entry.operator === "equal" || entry.operator === "notEqual";
      leafLosses.add(equality ? parseExcelWildcardPattern(entry.value) ? "unmatchedValue" : "unsupportedWildcard"
        : Number.isFinite(Number(entry.value)) ? "unsupportedComparison" : "nonFiniteThreshold");
    }
    for (const kind of leafLosses) losses.add(kind);
    return leaf;
  });
  if (leaves.some((leaf) => !leaf)) return null;
  if (leaves.length === 1) return leaves[0]!;
  if (leaves.length === 2) {
    return {
      type: "compound",
      operator: criterion.join,
      criteria: [leaves[0]!, leaves[1]!],
    };
  }
  losses.add("unsupportedComparison");
  return null;
}


/** Verify only the evaluated body, using normalized values and authored formats.
 * Source hidden bits survive table snapshot attribution and collapsed outlines. */
function verifyDateGroups(criterion: Extract<WorksheetFilterCriterion, {type: "oneOf"}>, sheet: Worksheet,
  body: RectBounds | null, col: number, isHiddenInFile: (row: number) => boolean, losses: Set<XlsxFilterLossKind>): void {
  let matchedGroup = false, visibleMismatch = false;
  const groupsOnly = {...criterion, values: [], includeBlank: false};
  for (let row = body?.topLeft.row ?? 1; row <= (body?.bottomRight.row ?? 0); row++) {
    const base = sheet.cells[cellKey(row, col)];
    const cell = base && {...base,
      value: typeof base.value === "number" ? numberBackend.fromNumber(base.value) : base.value,
      format: resolveAuthoredCellFormat(base.format, sheet.rowFormats, sheet.columnFormats, row, col)};
    const context = {temporalKind: getCellTemporalKind(cell)};
    const grouped = matchesWorksheetFilterCriterion(cell, groupsOnly, context);
    const matches = matchesWorksheetFilterCriterion(cell, criterion, context);
    if (grouped) matchedGroup = true;
    if (!isHiddenInFile(row) && !matches) visibleMismatch = true;
  }
  if (!matchedGroup) losses.add("unmatchedDateGroup");
  else if (visibleMismatch) losses.add("unverifiedDateGroup");
}

export function coreAutoFilterToState(
  source: XlsxCoreAutoFilterRecord,
  sheet: Worksheet,
  differentialStyles: readonly XlsxCoreConcreteStyleRecord[],
  warnings: WarningBag,
  sheetName: string,
  dateSystem: XlsxCoreDateSystem,
  isHiddenInFile: (row: number) => boolean,
  body = getSpreadsheetTableDataBodyBounds({range: source.range, hasHeaders: true}),
  colorTheme?: ColorTheme,
): {filter: WorksheetFilter; loss: XlsxFilterLoss} {
  const descriptions: {col: number; kinds: readonly XlsxFilterLossKind[]}[] = [...(source.unsupportedColumns ?? [])];
  const lossyColumns = new Set(descriptions.map(column => column.col));
  const criteria: Record<number, WorksheetFilterCriterion> = {};
  for (const column of source.columns) {
    if (lossyColumns.has(column.col)) continue;
    const losses = new Set<XlsxFilterLossKind>();
    const mapped = coreFilterCriterionToState(
      column.criterion,
      sheet,
      body,
      column.col,
      differentialStyles,
      losses,
      dateSystem,
      colorTheme,
    );
    if (mapped?.type === "oneOf" && mapped.dateGroups) verifyDateGroups(mapped, sheet, body, column.col, isHiddenInFile, losses);
    if (mapped && !losses.size) criteria[column.col] = mapped;
    else {
      lossyColumns.add(column.col);
      descriptions.push({col: column.col, kinds: [...losses]});
    }
  }
  let sort: WorksheetFilterSort | undefined;
  if (source.sort?.kind === "value") {
    sort = { kind: "value", col: source.sort.col, order: source.sort.order };
  } else if (source.sort) {
    const style = differentialStyles[source.sort.differentialStyleIndex];
    if (!style) {
      warnings.add("tables-and-filters", "A color sort referencing a missing style was not imported.", sheetName);
    } else {
      const color = source.sort.target === "fill" ? style.fillColor : style.font?.color;
      sort = {
        kind: "color",
        col: source.sort.col,
        target: source.sort.target === "fill" ? "bgColor" : "textColor",
        ...(color ? { color } : {}),
      };
    }
  }
  return {filter: {
    range: source.range,
    criteria,
    ...(sort ? { sort } : {}),
  }, loss: {lossyColumns, descriptions}};
}


const SUBTOTAL_FUNCTIONS = new Map<number, NonNullable<SpreadsheetTableColumn["total"]>["function"]>([
  [101, "average"],
  [102, "countNums"],
  [103, "count"],
  [104, "max"],
  [105, "min"],
  [107, "stdDev"],
  [109, "sum"],
  [110, "var"],
]);


function inferStandardTableTotalFormula(
  formula: string | undefined,
): NonNullable<SpreadsheetTableColumn["total"]>["function"] | undefined {
  if (!formula) return undefined;
  const match = formula.match(
    /^SUBTOTAL\(\s*(10[1-9]|110)\s*,\s*(?:[\p{L}_\\][\p{L}\p{N}_.]*\s*)?\[[^\]]+\]\s*\)$/iu,
  );
  return match?.[1] ? SUBTOTAL_FUNCTIONS.get(Number(match[1])) : undefined;
}


function coreTableColumnToState(
  source: XlsxCoreTableRecord["columns"][number],
  index: number,
): SpreadsheetTableColumn {
  const inferredTotalFunction = source.totalFunction === "custom"
    ? inferStandardTableTotalFormula(source.totalFormula)
    : undefined;
  const customFormula = source.totalFormula
    ? `=${source.totalFormula}`
    : undefined;
  const total = inferredTotalFunction
    ? { function: inferredTotalFunction }
    : customFormula
    ? { function: "none" as const, customFormula }
    : source.totalFunction && source.totalFunction !== "none" && source.totalFunction !== "custom"
      ? { function: source.totalFunction }
      : undefined;
  return {
    id: `column_${index + 1}`,
    name: source.name,
    index,
    ...(source.calculatedFormula
      ? { calculatedFormula: `=${source.calculatedFormula}` }
      : {}),
    ...(total ? { total } : {}),
  };
}


export function coreTablesToState(
  source: XlsxCoreWorkbookRecord,
  sheetOrder: readonly string[],
  sheets: Record<string, Worksheet>,
  warnings: WarningBag,
  definedNames: readonly string[] = [],
): Record<string, XlsxBridgeTable> {
  const result: Record<string, XlsxBridgeTable> = {};
  const occupiedNames = new XlsxNameSet(definedNames);
  source.sheets.forEach((sheet, sheetIndex) => {
    const sheetId = sheetOrder[sheetIndex];
    const stateSheet = sheetId ? sheets[sheetId] : undefined;
    if (!sheetId || !stateSheet) return;
    const isHiddenInFile = createHiddenInFilePredicate(sheet.rows);
    (sheet.tables ?? []).forEach((table, tableIndex) => {
      if (!isValidSpreadsheetTableName(table.name) || table.columns.some(column => !column.name.trim())) {
        warnings.add("tables-and-filters", `Table ${JSON.stringify(table.name)} has an invalid decoded name or column name and was not imported.`, sheet.name);
        return;
      }
      if (occupiedNames.has(table.name)) {
        warnings.add("tables-and-filters", `Table ${JSON.stringify(table.name)} conflicts with another name at runtime or on export and was not imported.`, sheet.name);
        return;
      }
      occupiedNames.add(table.name);
      const reservedColumns = new XlsxNameSet(table.columns.map(column => column.name));
      const occupiedColumns = new XlsxNameSet();
      const columns = table.columns.map((column, index) => {
        let name = column.name;
        if (occupiedColumns.has(name)) {
          const stem = name.trim();
          let suffix = 1;
          do {name = `${stem}_${suffix++}`;} while (reservedColumns.has(name));
          reservedColumns.add(name);
          warnings.add("tables-and-filters", `Table ${JSON.stringify(table.name)} column ${JSON.stringify(column.name)} was renamed to ${JSON.stringify(name)} to keep names unique at runtime and on export.`, sheet.name);
        }
        occupiedColumns.add(name);
        return coreTableColumnToState({...column, name}, index);
      });
      const id = `xlsx-table-${sheetIndex + 1}-${tableIndex + 1}`;
      const mapping = table.autoFilter
        ? coreAutoFilterToState(
            table.autoFilter,
            stateSheet,
            source.differentialStyles ?? [],
            warnings,
            sheet.name,
            source.dateSystem,
            isHiddenInFile,
            getSpreadsheetTableDataBodyBounds(table),
            source.colorTheme,
          )
        : undefined;
      const filter = mapping?.filter;
      const styleName = table.style.name;
      if (styleName && styleName !== "TableStyleMedium2" && !isFixedTableStyle(source, styleName)) {
        warnings.add("tables-and-filters", "SpreadsheetML table theme colors are approximated with the supported model's table palette.", sheet.name);
      }
      result[id] = {
        ...(mapping ? {filterLoss: mapping.loss} : {}),
        id,
        name: table.name,
        sheetId,
        range: table.range,
        hasHeaders: table.hasHeaders,
        ...(table.showTotals ? { showTotals: true } : {}),
        style: {
          showHeaderRow: table.hasHeaders,
          showFilterButtons: table.showFilterButtons,
          bandedRows: table.style.bandedRows,
          bandedColumns: table.style.bandedColumns,
          firstColumn: table.style.firstColumn,
          lastColumn: table.style.lastColumn,
        },
        columns,
        ...(table.hasHeaders && filter && (Object.keys(filter.criteria).length > 0 || filter.sort)
          ? {
              filter: {
                criteria: filter.criteria,
                ...(filter.sort ? { sort: filter.sort } : {}),
              },
            }
          : {}),
      };
    });
  });
  return result;
}


function stateTableFormulaToCore(formula: string, tableName: string): string {
  const trimmed = formula.trim();
  const expression = trimmed.startsWith("=") ? trimmed.slice(1) : trimmed;
  if (!expression) {
    throw new XlsxWorkbookFormatError(
      "invalid-file",
      `Table ${JSON.stringify(tableName)} contains an empty formula.`,
    );
  }
  return expression;
}


function serializeWorksheetFilterValue(value: WorksheetFilterValue): string {
  return typeof value === "boolean" ? (value ? "TRUE" : "FALSE") : String(value);
}


function escapeExcelFilterPattern(value: WorksheetFilterValue): string {
  return serializeWorksheetFilterValue(value).replace(/[~*?]/g, (character) => `~${character}`);
}


function stateFilterLeafToCoreCustom(
  criterion: WorksheetFilterLeafCriterion,
): XlsxCoreCustomFilterRecord | null {
  switch (criterion.type) {
    case "blank":
      return { operator: "equal", value: "" };
    case "nonBlank":
      return { operator: "notEqual", value: "" };
    case "equals":
    case "notEquals":
      return {
        operator: criterion.type === "equals" ? "equal" : "notEqual",
        value: escapeExcelFilterPattern(criterion.value),
      };
    case "contains":
    case "notContains":
      return {
        operator: criterion.type === "contains" ? "equal" : "notEqual",
        value: `*${escapeExcelFilterPattern(criterion.value)}*`,
      };
    case "beginsWith":
    case "notBeginsWith":
      return {
        operator: criterion.type === "beginsWith" ? "equal" : "notEqual",
        value: `${escapeExcelFilterPattern(criterion.value)}*`,
      };
    case "endsWith":
    case "notEndsWith":
      return {
        operator: criterion.type === "endsWith" ? "equal" : "notEqual",
        value: `*${escapeExcelFilterPattern(criterion.value)}`,
      };
    case "greaterThan":
    case "dateAfter":
      return { operator: "greaterThan", value: String(criterion.value) };
    case "greaterThanOrEqual":
    case "dateOnOrAfter":
      return { operator: "greaterThanOrEqual", value: String(criterion.value) };
    case "lessThan":
    case "dateBefore":
      return { operator: "lessThan", value: String(criterion.value) };
    case "lessThanOrEqual":
    case "dateOnOrBefore":
      return { operator: "lessThanOrEqual", value: String(criterion.value) };
    case "dateEquals":
      return { operator: "equal", value: String(criterion.value) };
    case "dateNotEquals":
      return { operator: "notEqual", value: String(criterion.value) };
    case "color":
      return null;
  }
}


function stateFilterColorStyle(
  target: "bgColor" | "textColor",
  color: string | undefined,
): XlsxCoreConcreteStyleRecord {
  if (!color) return {};
  return target === "bgColor"
    ? { fillColor: color }
    : { font: { color } };
}


function stateFilterCriterionToCore(
  criterion: WorksheetFilterCriterion,
  styleRegistry: CoreDifferentialStyleRegistry,
  warnings: WarningBag,
  sheetName: string,
): XlsxCoreFilterCriterionRecord | null {
  if (criterion.type === "oneOf") {
    return {
      kind: "values",
      values: criterion.values.map(serializeWorksheetFilterValue),
      ...(criterion.dateGroups ? {dateGroups: criterion.dateGroups.map(group => ({...group}))} : {}),
      includeBlank: criterion.includeBlank === true,
    };
  }
  if (criterion.type === "color") {
    return {
      kind: "color",
      target: criterion.target === "bgColor" ? "fill" : "font",
      differentialStyleIndex: styleRegistry.addRequired(
        stateFilterColorStyle(criterion.target, criterion.color),
      ),
    };
  }
  if (criterion.type === "compound") {
    const criteria = criterion.criteria.map(stateFilterLeafToCoreCustom);
    if (criteria.some((entry) => !entry)) {
      warnings.add(
        "tables-and-filters",
        "A compound color filter was not exported because SpreadsheetML cannot combine it with custom comparisons.",
        sheetName,
      );
      return null;
    }
    return {
      kind: "custom",
      join: criterion.operator,
      criteria: criteria as [XlsxCoreCustomFilterRecord, XlsxCoreCustomFilterRecord],
    };
  }
  const custom = stateFilterLeafToCoreCustom(criterion);
  return custom ? { kind: "custom", join: "and", criteria: [custom] } : null;
}


export function stateAutoFilterToCore(
  filter: WorksheetFilter | NonNullable<SpreadsheetTable["filter"]>,
  range: XlsxCoreAutoFilterRecord["range"],
  styleRegistry: CoreDifferentialStyleRegistry,
  warnings: WarningBag,
  sheetName: string,
): XlsxCoreAutoFilterRecord {
  const columns = Object.entries(filter.criteria)
    .map(([key, criterion]) => ({ col: Number(key), criterion }))
    .filter(({ col }) => (
      Number.isInteger(col) && col >= range.start.col && col <= range.end.col
    ))
    .sort((left, right) => left.col - right.col)
    .flatMap(({ col, criterion }) => {
      const mapped = stateFilterCriterionToCore(
        criterion,
        styleRegistry,
        warnings,
        sheetName,
      );
      return mapped ? [{ col, criterion: mapped }] : [];
    });
  let sort: XlsxCoreAutoFilterRecord["sort"];
  if (filter.sort?.kind === "value") {
    sort = { kind: "value", col: filter.sort.col, order: filter.sort.order };
  } else if (filter.sort) {
    sort = {
      kind: "color",
      col: filter.sort.col,
      target: filter.sort.target === "bgColor" ? "fill" : "font",
      differentialStyleIndex: styleRegistry.addRequired(
        stateFilterColorStyle(filter.sort.target, filter.sort.color),
      ),
    };
  }
  return { range, columns, ...(sort ? { sort } : {}) };
}


export function stateTableToCore(
  table: SpreadsheetTable,
  tableId: number,
  warnings: WarningBag,
  sheetName: string,
  differentialStyleRegistry: CoreDifferentialStyleRegistry,
): XlsxCoreTableRecord {
  if (!isValidSpreadsheetTableName(table.name) || table.name !== table.name.trim()) {
    throw new XlsxWorkbookFormatError(
      "invalid-file",
      `Table ${JSON.stringify(table.name)} has an invalid SpreadsheetML name.`,
    );
  }
  const style = normalizeSpreadsheetTableStyleOptions(undefined, table.style);
  if (table.hasHeaders && !style.showHeaderRow) {
    warnings.add(
      "tables-and-filters",
      "Hidden table header rows are exported as visible headers.",
      sheetName,
    );
  }
  const filterRange = {
    start: table.range.start,
    end: {
      row: table.range.end.row - (table.showTotals ? 1 : 0),
      col: table.range.end.col,
    },
  };
  return {
    id: tableId,
    name: table.name,
    range: table.range,
    hasHeaders: table.hasHeaders,
    showTotals: table.showTotals === true,
    showFilterButtons: table.hasHeaders && style.showFilterButtons,
    ...(table.hasHeaders && (style.showFilterButtons || table.filter)
      ? {
          autoFilter: table.filter
            ? stateAutoFilterToCore(
                table.filter,
                filterRange,
                differentialStyleRegistry,
                warnings,
                sheetName,
              )
            : { range: filterRange, columns: [] },
        }
      : {}),
    columns: table.columns.map((column, index) => {
      const customFormula = column.total?.customFormula;
      return {
        id: index + 1,
        name: column.name,
        ...(column.calculatedFormula
          ? { calculatedFormula: stateTableFormulaToCore(column.calculatedFormula, table.name) }
          : {}),
        ...(customFormula
          ? {
              totalFunction: "custom" as const,
              totalFormula: stateTableFormulaToCore(customFormula, table.name),
            }
          : column.total
            ? { totalFunction: column.total.function }
            : {}),
      };
    }),
    style: {
      name: fixedTableStyleName,
      firstColumn: style.firstColumn,
      lastColumn: style.lastColumn,
      bandedRows: style.bandedRows,
      bandedColumns: style.bandedColumns,
    },
  };
}

const filterLossLabels: Record<XlsxFilterLossKind, string> = {
  extension: "extensions", dynamic: "dynamic filters", top10: "ranking filters", icon: "icon filters", dateGroup: "date groups msheet cannot read",
  calendar: "non-Gregorian calendar groups", unmatchedDateGroup: "date groups no cell matches",
  unverifiedDateGroup: "date groups that disagree with the rows shown in the file (the file may be out of date)",
  extraComparisons: "extra comparisons", multipleCriteria: "multiple criterion types",
  unmatchedValue: "values that match no cell (e.g. formatted numbers such as 1,234)", missingDxf: "missing color styles", unsupportedWildcard: "unsupported wildcards",
  unverifiedValue: "values msheet could not check (formulas without cached results)", roundedValue: "rounded numeric values",
  epochFormula: "formulas whose results change in msheet's date system",
  unmatchedColor: "colors that match no cell's own format",
  nonFiniteThreshold: "non-finite thresholds", unsupportedComparison: "unsupported comparisons",
};

/** Bridge imports have no prepared runtime filter mode; only runtime imports
 * can state the SUBTOTAL consequence. Both adapters share the loss wording. */
export function addFilterLossWarnings(mapped: XlsxBridgeDocument, warnings: WarningBag, filterMode?: (sheetId: string) => boolean): void {
  for (const id of mapped.sheetOrder) {
    const sheet = mapped.sheets[id];
    const regions = [
      ...(sheet.filters && sheet.filterLoss ? [{range: sheet.filters.range, loss: sheet.filterLoss, name: "", criteria: sheet.filters.criteria}] : []),
      ...Object.values(mapped.tables ?? {}).filter(table => table.sheetId === id && table.filterLoss)
        .map(table => ({range: table.range, loss: table.filterLoss!, name: ` (table ${JSON.stringify(table.name)})`, criteria: table.filter?.criteria})),
    ];
    for (const {range, loss, name, criteria} of regions) if (loss.lossyColumns.size) {
      const reference = `${colToLetter(range.start.col)}${range.start.row + 1}:${colToLetter(range.end.col)}${range.end.row + 1}`;
      const details = [...loss.descriptions].sort((a, b) => a.col - b.col).map(column => `column ${colToLetter(column.col)}: ${column.kinds.map(kind => filterLossLabels[kind]).join(", ")}`).join("; ");
      const consequence = Object.keys(criteria ?? {}).length
        ? "Reapplying, changing or removing this filter unhides them; only the remaining criteria are then evaluated."
        : name ? "Changing this filter or unhiding the rows shows them." : "Changing or removing this filter unhides them.";
      warnings.add("tables-and-filters", `Filter on ${sheet.name}!${reference}${name} uses criteria msheet cannot represent (${details}). Rows Excel hid stay hidden, but msheet will not re-evaluate those criteria. ${consequence}${filterMode?.(id) !== false ? "" : " SUBTOTAL counts manually hidden rows because the sheet is not in filter mode."}`, sheet.name);
    }
  }
}
