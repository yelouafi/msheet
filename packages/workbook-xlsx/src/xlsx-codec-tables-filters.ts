import {fixedTableStyleName, isFixedTableStyle} from "./xlsx-table-style";
import { cellKey } from "@msheet/core/cell-address";
import {
  isValidSpreadsheetTableName,
  normalizeSpreadsheetTableStyleOptions,
} from "@msheet/core/tables";
import type {
  SpreadsheetTable,
  SpreadsheetTableColumn,
  Worksheet,
  WorksheetFilter,
  WorksheetFilterCriterion,
  WorksheetFilterLeafCriterion,
  WorksheetFilterSort,
  WorksheetFilterValue,
} from "@msheet/core/types";
import { inferTemporalInputKindFromDisplayFormat } from "@msheet/formula";
import {
  XlsxWorkbookFormatError,
  type XlsxCoreAutoFilterRecord,
  type XlsxCoreCustomFilterRecord,
  type XlsxCoreFilterCriterionRecord,
  type XlsxCoreConcreteStyleRecord,
  type XlsxCoreTableRecord,
  type XlsxCoreWorkbookRecord,
} from "@msheet/xlsx";
import { CoreDifferentialStyleRegistry } from "./xlsx-codec-cells-styles";
import { WarningBag, XlsxNameSet } from "./xlsx-codec-shared";
function inferWorksheetFilterValue(
  raw: string,
  sheet: Worksheet,
  range: XlsxCoreAutoFilterRecord["range"],
  col: number,
): WorksheetFilterValue {
  for (let row = range.start.row + 1; row <= range.end.row; row += 1) {
    const cell = sheet.cells[cellKey(row, col)];
    if (!cell) continue;
    if (typeof cell.value === "string" && cell.value === raw) return cell.value;
    if (typeof cell.value === "number" && (cell.input === raw || String(cell.value) === raw)) {
      return cell.value;
    }
    if (typeof cell.value === "boolean" && (
      cell.input.toUpperCase() === raw.toUpperCase()
      || String(cell.value).toUpperCase() === raw.toUpperCase()
    )) return cell.value;
  }
  if (/^(?:true|false)$/i.test(raw)) return raw.toLowerCase() === "true";
  const numeric = Number(raw);
  return raw.trim() !== "" && Number.isFinite(numeric) ? numeric : raw;
}


function worksheetFilterColumnIsDate(
  sheet: Worksheet,
  range: XlsxCoreAutoFilterRecord["range"],
  col: number,
): boolean {
  for (let row = range.start.row + 1; row <= range.end.row; row += 1) {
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
  range: XlsxCoreAutoFilterRecord["range"],
  col: number,
): WorksheetFilterLeafCriterion | null {
  const { operator, value: raw } = filter;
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
      : inferWorksheetFilterValue(wildcard.value, sheet, range, col);
    if (
      !wildcard.leading
      && !wildcard.trailing
      && typeof inferredValue === "number"
      && worksheetFilterColumnIsDate(sheet, range, col)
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
  const value = Number(raw);
  if (!Number.isFinite(value)) return null;
  const date = worksheetFilterColumnIsDate(sheet, range, col);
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
  range: XlsxCoreAutoFilterRecord["range"],
  col: number,
  differentialStyles: readonly XlsxCoreConcreteStyleRecord[],
  warnings: WarningBag,
  sheetName: string,
): WorksheetFilterCriterion | null {
  if (criterion.kind === "values") {
    return {
      type: "oneOf",
      values: criterion.values.map((value) => inferWorksheetFilterValue(value, sheet, range, col)),
      ...(criterion.includeBlank ? { includeBlank: true } : {}),
    };
  }
  if (criterion.kind === "color") {
    const style = differentialStyles[criterion.differentialStyleIndex];
    if (!style) {
      warnings.add("tables-and-filters", "A color filter referencing a missing style was not imported.", sheetName);
      return null;
    }
    const color = criterion.target === "fill" ? style.fillColor : style.font?.color;
    return {
      type: "color",
      target: criterion.target === "fill" ? "bgColor" : "textColor",
      ...(color ? { color } : {}),
    };
  }
  const leaves = criterion.criteria.map((entry) => (
    coreCustomFilterToState(entry, sheet, range, col)
  ));
  if (leaves.some((leaf) => !leaf)) {
    warnings.add("tables-and-filters", "An unsupported wildcard filter was not imported.", sheetName);
    return null;
  }
  if (leaves.length === 1) return leaves[0]!;
  if (leaves.length === 2) {
    return {
      type: "compound",
      operator: criterion.join,
      criteria: [leaves[0]!, leaves[1]!],
    };
  }
  return null;
}


export function coreAutoFilterToState(
  source: XlsxCoreAutoFilterRecord,
  sheet: Worksheet,
  differentialStyles: readonly XlsxCoreConcreteStyleRecord[],
  warnings: WarningBag,
  sheetName: string,
): WorksheetFilter {
  const criteria: Record<number, WorksheetFilterCriterion> = {};
  for (const column of source.columns) {
    const mapped = coreFilterCriterionToState(
      column.criterion,
      sheet,
      source.range,
      column.col,
      differentialStyles,
      warnings,
      sheetName,
    );
    if (mapped) criteria[column.col] = mapped;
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
  return {
    range: source.range,
    criteria,
    ...(sort ? { sort } : {}),
  };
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
): Record<string, SpreadsheetTable> {
  const result: Record<string, SpreadsheetTable> = {};
  const occupiedNames = new XlsxNameSet(definedNames);
  source.sheets.forEach((sheet, sheetIndex) => {
    const sheetId = sheetOrder[sheetIndex];
    const stateSheet = sheetId ? sheets[sheetId] : undefined;
    if (!sheetId || !stateSheet) return;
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
      const filter = table.autoFilter
        ? coreAutoFilterToState(
            table.autoFilter,
            stateSheet,
            source.differentialStyles ?? [],
            warnings,
            sheet.name,
          )
        : undefined;
      const styleName = table.style.name;
      if (styleName && styleName !== "TableStyleMedium2" && !isFixedTableStyle(source, styleName)) {
        warnings.add("tables-and-filters", "SpreadsheetML table theme colors are approximated with the supported model's table palette.", sheet.name);
      }
      result[id] = {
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
