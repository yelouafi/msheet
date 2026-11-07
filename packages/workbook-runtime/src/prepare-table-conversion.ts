import {resolveChartSeriesSource} from "./chart-series-source";
import {PackedCellCodec} from "./internal/packed-cell-codec";
import {readCandidateChartSeriesName} from "./read-candidate-chart-series-name";
import {prepareTableConversionFormulaBases} from "./prepare-table-conversion-formula-bases";
import {prepareTableTotalBorders} from "./features/table-total-borders";
import {isCoordInBounds, normalizeBounds} from "@msheet/core/bounds";
import {ownData, type Immutable} from "./internal/owned-data";
import {CellEditor, type CellChange} from "./internal/cell-store";
import type {WorkbookState, AuthoredCell} from "./model/workbook";
import type {CalculationBudget, CalculationLimits} from "./model/calculation-limits";
import {prepareTableCellFormats} from "./features/table-cell-formats";
import {prepareTableRangeFilter} from "./features/table-range-filter";
import {prepareTablePivotSource} from "./features/table-pivot-source";
import {prepareTableRangeReferences} from "./features/table-range-references";
import {prepareFormulaRewrite} from "./features/sheet-references";
import {readChartSeriesDefinitions} from "./read-chart-series-definitions";
import {readWorkbookChartData} from "./read-workbook-chart-data";
import {positionChartCategoryStyles} from "@msheet/core/charts";

/** Build one unpublished conversion candidate. Deletion remains a separate
 * operation: conversions preserve worksheet meaning and dependent owners. */
export function prepareTableConversion(state: Immutable<WorkbookState>, tableId: string,
  hiddenHeaderPolicy: "reveal" | "reject", limits: CalculationLimits, budget: CalculationBudget) {
  const {document} = state, table = document.tables[tableId];
  if (typeof tableId !== "string" || !Object.hasOwn(document.tables, tableId)) throw new TypeError("The table does not exist.");
  const sheet = document.sheets[table.sheetId], grid = {rows: sheet.gridRows, cols: sheet.gridCols};
  const formatted = prepareTableCellFormats(table, sheet.cells, hiddenHeaderPolicy, budget, sheet);
  const filter = prepareTableRangeFilter(table, grid, budget);
  const borders = prepareTableTotalBorders(table, sheet.borderEdges, state.identities.nextBorderOrder, "preserve", budget);
  const filters = {...sheet.filters};
  if (filter) {
    let id = `converted-${table.id}`, suffix = 1;
    while (Object.hasOwn(filters, id)) {budget.charge("maxExpressionSteps", 1); id = `converted-${table.id}-${suffix++}`;}
    filters[id] = filter;
  }
  const sources = Object.fromEntries(Object.entries(document.pivotSources).map(([id, source]) =>
    [id, prepareTablePivotSource(source, table, grid, budget)]));
  const tables = {...document.tables}; delete tables[table.id];
  const bindingTable = {id: table.id, name: table.name, sheetId: table.sheetId, range: table.range, hasHeaders: table.hasHeaders,
    ...(table.showTotals === undefined ? {} : {showTotals: table.showTotals}), columns: table.columns.map(({id, name, index}) => ({id, name, index}))};
  const bases = prepareTableConversionFormulaBases(document, table.name, budget);
  const rewritten = prepareFormulaRewrite({sheets: {...bases.sheets, [sheet.id]: {...bases.sheets[sheet.id], cells: formatted.cells, borderEdges: borders.edges,
    ...(filter ? {filters} : {})}}, tables, names: bases.names, programs: state.calculation.programs, budget,
    bindingTransform: {kind: "convertTableToRange", sheetName: sheet.name, table: bindingTable},
    rewrite: (formula, owner) => prepareTableRangeReferences(formula, table, sheet.name, {...owner,
      includeImplicit: owner.tableId === table.id || owner.sheetId === sheet.id && owner.cell !== undefined && isCoordInBounds(normalizeBounds(table.range), owner.cell)}, budget)});
  const objects = {...document.sheetObjects};
  for (const [id, object] of Object.entries(objects)) {
    budget.charge("maxCellReads", 1);
    if (object.kind !== "chart" || object.chart?.source?.kind !== "table" || object.chart.source.tableId !== tableId) continue;
    const chart = object.chart, definitions = readChartSeriesDefinitions(state, object.sheetId, chart, limits, budget, {includeSource: true});
    const series = definitions.series.map(spec => {
      if (spec.sourceIndex === undefined && !spec.sourceLine) return spec;
      const source = resolveChartSeriesSource(spec, definitions.sourceSeries, chart.source?.orientation);
      if (!source?.valuesSource) throw new TypeError("A chart has an unresolved table series.");
      const {sourceIndex: _index, sourceLine: _line, ...presentation} = spec;
      // A generated/disambiguated source label may differ from its header cell.
      // Preserve that display name explicitly; ordinary header labels stay live.
      const inheritedName = source.nameSource && readCandidateChartSeriesName(state, {nameSource: source.nameSource}, budget) === source.name
        ? {nameSource: source.nameSource} : {name: source.name};
      return {...presentation, valuesSource: source.valuesSource,
        ...(!spec.name && !spec.nameSource ? inheritedName : {}),
        ...(spec.style || !chart.seriesStyles?.[source.sourceIndex!] ? {} : {style: chart.seriesStyles[source.sourceIndex!]})};
    });
    // The converted chart is sourceless, so its category styles become positional.
    const {source: _source, categoryStyles: lineStyles, ...rest} = chart;
    const resolved = lineStyles?.length ? readWorkbookChartData(state, object.sheetId, {...chart, dataOptions: {...chart.dataOptions,
      includeFilteredRows: true, includeHiddenRows: true, includeHiddenColumns: true}}, limits, budget)?.categories : undefined;
    const categoryStyles = positionChartCategoryStyles(lineStyles, (resolved ?? []).flatMap(category =>
      category.presentationIndex === undefined ? [] : [[category.index, category.presentationIndex] as const]));
    budget.charge("maxMaterializedCells", categoryStyles?.length ?? 0);
    objects[id] = ownData({...object, chart: {...rest, series, ...(categoryStyles ? {categoryStyles} : {}),
      ...(!chart.categorySource && definitions.sourceCategorySource ? {categorySource: definitions.sourceCategorySource} : {})}});
  }
  const changes: Record<string, readonly CellChange<AuthoredCell>[]> = {...rewritten.changes};
  const editor = new CellEditor<AuthoredCell>(sheet.cells, new PackedCellCodec<AuthoredCell>());
  for (const change of [...formatted.changes, ...(rewritten.changes[sheet.id] ?? [])]) {
    budget.charge("maxMaterializedCells", 1);
    if (change.after.present) editor.set(change.row, change.col, change.after.value);
    else editor.delete(change.row, change.col);
  }
  changes[sheet.id] = editor.finish().changes;
  return {state: ownData({...state, identities: {...state.identities, nextBorderOrder: borders.nextOrder}, document: {...document, sheets: rewritten.sheets, tables: rewritten.tables,
    namedRanges: rewritten.names, pivotSources: sources, sheetObjects: objects}}), changes};
}
