import { isStaticReferenceName } from "./static-reference-name";
import { decodeDocumentAreaReference } from "./document-area-reference";
import type { ChartRangeReference } from "../model/chart";
import type { ChartDataSource } from "../model/chart";
import type { NamedRange } from "@msheet/core/types";
import {decodeNameReferenceScope} from "./name-reference-scope";
import { ownData, type Immutable } from "../internal/owned-data";
import { readDocumentRecord as record } from "../model/document-record";
import type { CalculationBudget } from "../model/calculation-limits";
import { resolveStoredName } from "./names";

type Sheets = Readonly<Record<string, {readonly gridRows: number; readonly gridCols: number}>>;
export function decodeDocumentChartCell(input: unknown, sheets: Sheets) {
  const value = record(input, ["sheetId", "cell"]);
  const reference = decodeDocumentChartRectangle({sheetId: value.sheetId, range: {start: value.cell, end: value.cell}}, sheets);
  return ownData({sheetId: reference.sheetId, cell: reference.range.start});
}
function decodeDocumentChartRectangle(input: unknown, sheets: Sheets) {
  const value = record(input, ["sheetId", "range"]);
  if (typeof value.sheetId !== "string" || !Object.hasOwn(sheets, value.sheetId)) throw new TypeError("Missing chart reference sheet.");
  const sheet = sheets[value.sheetId], range = record(value.range, ["start", "end"]);
  function coord(input: unknown) {
    const value = record(input, ["row", "col"]);
    if (typeof value.row !== "number" || !Number.isSafeInteger(value.row) || value.row < 0 || value.row >= sheet.gridRows
      || typeof value.col !== "number" || !Number.isSafeInteger(value.col) || value.col < 0 || value.col >= sheet.gridCols) throw new TypeError("Chart range is outside its sheet.");
    return {row: value.row, col: value.col};
  }
  const start = coord(range.start), end = coord(range.end);
  if (start.row > end.row || start.col > end.col) throw new TypeError("Unordered chart range.");
  return ownData({sheetId: value.sheetId, range: {start, end}});
}

export function decodeDocumentChartRange(input: unknown, sheets: Sheets, budget: CalculationBudget): Immutable<ChartRangeReference> {
  const value = record(input, ["sheetId", "range", "areas"]);
  if (value.range !== undefined && value.areas !== undefined) throw new TypeError("Ambiguous chart reference membership.");
  if (value.areas === undefined) return decodeDocumentChartRectangle(input, sheets);
  const reference = decodeDocumentAreaReference({sheetId: value.sheetId, areas: value.areas}, budget);
  if (!Object.hasOwn(sheets, reference.sheetId)) throw new TypeError("Missing chart reference sheet.");
  const sheet = sheets[reference.sheetId];
  for (const area of reference.areas) {
    budget.charge("maxCellReads", 1);
    if (area.end.row >= sheet.gridRows || area.end.col >= sheet.gridCols) throw new TypeError("Chart range is outside its sheet.");
  }
  return reference.areas.length === 1 ? ownData({sheetId: reference.sheetId, range: reference.areas[0]}) : reference;
}

/** Ordinary charts can retain unresolved Pivot-result sources. PivotCharts
 * require a live Pivot owner; named sources resolve in the chart sheet's scope. */
export function decodeDocumentChartSource(input: unknown, context: {
  readonly sheets: Sheets;
  readonly tables: Readonly<Record<string, {readonly columns: readonly {readonly id: string}[]}>>;
  readonly names: Readonly<Record<string, Immutable<NamedRange>>>;
  readonly pivots: Readonly<Record<string, {readonly id: string}>>;
  readonly sheetId: string;
  readonly pivotChart: boolean;
}, budget: CalculationBudget): Immutable<ChartDataSource> {
  const value = record(input, ["kind", "orientation", "sheetId", "range", "areas", "tableId", "columnIds", "includeTotals", "name", "pivotTableId", "layout", "scope"]);
  if (value.orientation !== "rows" && value.orientation !== "columns") throw new TypeError("Invalid chart source orientation.");
  if (context.pivotChart && value.kind !== "pivotTableResult") throw new TypeError("PivotChart requires a Pivot-result source.");
  const text = (input: unknown) => {
    if (typeof input !== "string" || !input.trim()) throw new TypeError("Invalid chart source identity.");
    return input;
  };
  switch (value.kind) {
    case "range": {
      record(value, ["kind", "orientation", "sheetId", "range", "areas", "layout"]);
      if (value.layout !== undefined && value.layout !== "bubble") throw new TypeError("Invalid chart source layout.");
      return ownData({kind: "range", orientation: value.orientation, ...(value.layout === undefined ? {} : {layout: value.layout}), ...decodeDocumentChartRange({sheetId: value.sheetId, ...(value.range === undefined ? {} : {range: value.range}), ...(value.areas === undefined ? {} : {areas: value.areas})}, context.sheets, budget)});
    }
    case "table": {
      record(value, ["kind", "orientation", "tableId", "columnIds", "includeTotals"]);
      const tableId = text(value.tableId);
      if (!Object.hasOwn(context.tables, tableId)) throw new TypeError("Missing chart source table.");
      if (value.includeTotals !== undefined && typeof value.includeTotals !== "boolean") throw new TypeError("Invalid chart totals flag.");
      let columnIds: string[] | undefined;
      if (value.columnIds !== undefined) {
        if (!Array.isArray(value.columnIds)) throw new TypeError("Invalid chart source columns.");
        const columns = context.tables[tableId].columns;
        budget.charge("maxMaterializedCells", columns.length + value.columnIds.length);
        const known = new Set(columns.map(column => column.id)); columnIds = [];
        for (let index = 0; index < value.columnIds.length; index++) {
          const item = Object.getOwnPropertyDescriptor(value.columnIds, String(index));
          if (!item || !("value" in item) || typeof item.value !== "string" || !known.has(item.value)) throw new TypeError("Missing chart source column.");
          columnIds.push(item.value);
        }
      }
      return ownData({kind: "table", orientation: value.orientation, tableId, ...(columnIds === undefined ? {} : {columnIds}),
        ...(value.includeTotals === undefined ? {} : {includeTotals: value.includeTotals})});
    }
    case "namedRange": {
      record(value, ["kind", "orientation", "name", "scope"]);
      const scope = value.scope === undefined ? undefined : decodeNameReferenceScope(value.scope, context.sheets, budget);
      const name = text(value.name), target = resolveStoredName(context.names, name, context.sheetId, undefined, () => undefined, null, scope);
      if (!target || target.referenceError || target.refersTo !== undefined && (target.formulaBindings !== undefined || !isStaticReferenceName(target.refersTo, budget))) throw new TypeError("Unresolved chart named-range source.");
      return ownData({kind: "namedRange", orientation: value.orientation, name, ...(scope ? {scope} : {})});
    }
    case "pivotTableResult": {
      record(value, ["kind", "orientation", "pivotTableId"]);
      const pivotTableId = text(value.pivotTableId);
      if (context.pivotChart && !Object.hasOwn(context.pivots, pivotTableId)) throw new TypeError("Missing PivotChart owner.");
      return ownData({kind: "pivotTableResult", orientation: value.orientation, pivotTableId});
    }
    default: throw new TypeError("Invalid chart source kind.");
  }
}
