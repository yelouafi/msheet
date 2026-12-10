import {readSheetFilteredRows} from "@msheet/workbook-runtime";
import {validationFormulaBasis} from "@msheet/workbook-runtime";
import {resolveAuthoredCellFormat} from "@msheet/core/axis-formats";
import {hasSeparateFont, INHERITED_FONT_EXPORT_WARNING} from "./xlsx-codec-cells-styles";
import {resolveChartSeriesSource} from "@msheet/workbook-runtime";
import {mapRuntimeXlsxFormulas,mapFormulaExpression} from "./runtime-xlsx-formulas";
import {serializeSpreadsheetFormula} from "@msheet/xlsx";
import {exportBoundConditionalFormat, exportBoundValidation, hasIndependentFormulaCondition} from "./runtime-xlsx-rule-runs";
import {hasUniformBoundNameFormula} from "./runtime-xlsx-bound-names";
import {isNumericValue, numberBackend} from "@msheet/core/numeric";
import {collectRuntimeXlsxAuxiliaryNames} from "./runtime-xlsx-auxiliary-names";
import {rewriteWorkbookQualifiedNames} from "./runtime-xlsx-qualified-names";
import {SpreadsheetError} from "@msheet/core/errors";
import {cellKey} from "@msheet/core/cell-address";
import type {CellData, CellHyperlink, NamedRange, SheetObject, SpreadsheetTable, Worksheet} from "@msheet/core/types";
import {createWorkbookRuntime, loadWorkbookRuntime, createCalculationBudget, resolveCalculationLimits, type CalculationBudget, type WorkbookSnapshot, type WorkbookSerializationReadModel, type WorkbookLoadOptions, type WorkbookCellSnapshot} from "@msheet/workbook-runtime";
import {createPersistedPivotDefinition} from "@msheet/pivot";
import {XlsxWorkbookFormatError} from "@msheet/xlsx";
import {serializeXlsxWorkbook, type ParsedXlsxWorkbook} from "./xlsx-codec";
import type {XlsxPivotExportCapture} from "./xlsx-codec-pivots";
import {WarningBag, quoteExcelSheetName} from "./xlsx-codec-shared";
import {absoluteSelectionRangeReference} from "./xlsx-codec-validations";

/** Input has already passed the public runtime document decoder. Restore only
 * domain value instances; no legacy engine is constructed or consulted. */
function domainData(value: unknown): unknown {
  if (!value || typeof value !== "object") return value;
  if (Array.isArray(value)) return value.map(domainData);
  const data = value as Record<string, unknown>;
  if (data.kind === "error") return new SpreadsheetError(data.type as ConstructorParameters<typeof SpreadsheetError>[0], data.message as string | undefined);
  return Object.fromEntries(Object.entries(data).map(([key, item]) => [key, domainData(item)]));
}

/** Exports one validated committed version, including its displayed formula and
 * retained Pivot results. Compatibility losses are returned as warnings. */
export async function serializeRuntimeXlsxWorkbook(input: ReturnType<WorkbookSnapshot["document"]>, options: WorkbookLoadOptions = {}) {
  const loaded = loadWorkbookRuntime(input, options, () => {});
  if (loaded.status !== "loaded") throw new XlsxWorkbookFormatError("invalid-file", loaded.message);
  try {return await serializeSnapshot(loaded.runtime.snapshot().serializationReadModel(), createCalculationBudget(resolveCalculationLimits(options.calculationLimits)));}
  finally {loaded.runtime.dispose();}
}

async function serializeSnapshot(snapshot: WorkbookSerializationReadModel, ruleBudget: CalculationBudget) {
  const document = snapshot.document(), warnings = new WarningBag();
  const defaultsRuntime = createWorkbookRuntime({}, () => {});
  const defaultSettings = defaultsRuntime.snapshot().settings;
  defaultsRuntime.dispose();
  if (Object.entries(defaultSettings).some(([key, value]) => document.settings[key as keyof typeof defaultSettings] !== value)) {
    warnings.add("unsupported-content", "Custom workbook locale, formula language, input separators, date-entry order, currency preference and workbook name are not preserved in XLSX. Cell values, formulas and explicit cell formats are exported separately.");
  }
  if (document.results.automaticRows?.length) warnings.add("dimensions-approximated",
    "Automatically expanded rows retain their current height in XLSX, but their original minimum height is not preserved.");
  const names: Record<string, NamedRange> = {};
  for (const [id, source] of Object.entries(document.namedRanges)) {
    const {formulaBindings, ...name} = source;
    if (formulaBindings?.length && !hasUniformBoundNameFormula(snapshot, id, source)) warnings.add("named-ranges",
      `Named formula "${name.name}" loses its historical caller-specific references in XLSX. Reopening or recalculating may change results or produce #REF! errors. Save as .msheet to preserve these references.`,
      name.scope?.kind === "worksheet" ? document.sheets[name.scope.sheetId]?.name : undefined);
    names[id] = domainData(name) as NamedRange;
  }
  const occupiedNames = new Set([...Object.values(names).map(name => name.name.toLowerCase()), ...Object.values(document.tables).map(table => table.name.toLowerCase())]);
  for (const spelling of collectRuntimeXlsxAuxiliaryNames(document)) occupiedNames.add(spelling);
  let listName = 0;
  function defineListName(formula: string, sheetId: string): string {
    let name: string;
    do {name = `_msheet_list_${++listName}`;} while (occupiedNames.has(name.toLowerCase()) || Object.hasOwn(names, name));
    occupiedNames.add(name.toLowerCase());
    // Historical named-list expressions contain a name (possibly qualified)
    // or an invalidated reference, so their meaning has no A1 translation base.
    names[name] = {name, sheetId, start: {row: 0, col: 0}, end: {row: 0, col: 0},
      scope: {kind: "workbook"}, baseCell: {row: 0, col: 0}, refersTo: formula};
    return name;
  }
  let linkName = 0;
  function hyperlink(source: NonNullable<WorkbookCellSnapshot["hyperlink"]>, hostSheetId: string): CellHyperlink | undefined {
    if (source.kind === "namedRange" && source.scope) {
      const scope = source.scope;
      const resolved = scope.kind === "worksheet" && !document.sheets[scope.sheetId] ? null
        : snapshot.staticNamedReference(hostSheetId, source.name, scope);
      if (resolved?.status !== "resolved" || !resolved.areas.length || resolved.areas.some(area => area.sheetId !== resolved.areas[0].sheetId)) {
        warnings.add("hyperlinks", "An unresolved scoped named hyperlink was not exported.", document.sheets[hostSheetId].name);
        return undefined;
      }
      warnings.add("hyperlinks", "A scoped named hyperlink was exported as its current cell range; its defined-name binding was not preserved.", document.sheets[hostSheetId].name);
      const areas = resolved.areas.map(area => area.range), sheetId = resolved.areas[0].sheetId;
      const metadata = {...(source.tooltip === undefined ? {} : {tooltip: source.tooltip}), ...(source.display === undefined ? {} : {display: source.display})};
      source = areas.length === 1 ? {kind: "range", sheetId, range: areas[0], ...metadata} : {kind: "range", sheetId, areas, ...metadata};
    }
    if (source.kind !== "range" || !source.areas) return domainData(source) as CellHyperlink;
    const targetSheet = document.sheets[source.sheetId];
    if (!targetSheet) {
      warnings.add("hyperlinks", "A hyperlink targeting a missing worksheet was not exported.", document.sheets[hostSheetId].name);
      return undefined;
    }
    let name: string;
    do {name = `_msheet_link_${++linkName}`;} while (occupiedNames.has(name.toLowerCase()));
    occupiedNames.add(name.toLowerCase());
    const sheetName = targetSheet.name;
    names[name] = {name, sheetId: source.sheetId, start: {...source.areas[0].start}, end: {...source.areas[0].end},
      scope: {kind: "workbook"}, baseCell: {row: 0, col: 0},
      refersTo: "=" + source.areas.map(area => `${quoteExcelSheetName(sheetName)}!${absoluteSelectionRangeReference(area)}`).join(",")};
    return {kind: "namedRange", name, ...(source.tooltip === undefined ? {} : {tooltip: source.tooltip}), ...(source.display === undefined ? {} : {display: source.display})};
  }
  function cell(source: WorkbookCellSnapshot, sheetId: string, row: number, col: number): CellData {
    const {hyperlink: link, formulaHyperlinkTarget: formulaTarget, ...data} = source;
    const converted = link ? hyperlink(link, sheetId) : undefined;
    // Runtime formula snapshots always carry an explicit formula source. A
    // source-less literal may still have formula-looking input; the legacy
    // codec's input fallback must not reinterpret it. XLSX literals use value.
    const input = data.source === undefined && data.input.trimStart().startsWith("=") ? "" : data.input;
    const sheet = document.sheets[sheetId];
    const inherited = link || formulaTarget !== undefined
      ? resolveAuthoredCellFormat(data.format, sheet.rowFormats, sheet.columnFormats, row, col) : data.format;
    const format = {...inherited};
    const separateFont = hasSeparateFont(format);
    if (separateFont && format.textColor === undefined) {
      if (link || formulaTarget !== undefined) {
        warnings.add("hyperlinks", "Colorless hyperlink fonts retain the supported hyperlink presentation; Excel named hyperlink styles are not preserved.");
        if (data.format === undefined && formulaTarget !== undefined && document.defaultTextColor !== undefined) {
          // Formula links have no authored hyperlink element on reopen, so a
          // colorless full font would import as automatic black. Keep the
          // hyperlink palette link rather than capturing its current RGB.
          format.textColor = {kind: "theme", slot: "hlink"};
          warnings.add("hyperlinks", "Inherited formula hyperlink fonts were exported with the hyperlink theme color; their computed color behavior is not preserved.");
        }
      } else if (document.defaultTextColor !== undefined) {
        format.textColor = document.defaultTextColor;
        warnings.add("unsupported-cell-style", INHERITED_FONT_EXPORT_WARNING);
      }
    }
    return {...domainData(data) as CellData, input, ...(Object.keys(format).length ? {format} : {}), ...(converted ? {hyperlink: converted} : {})};
  }
  const sheets: Record<string, Worksheet> = {};
  for (const id of document.sheetOrder) {
    const {cells: authored, filters: regions, conditionalFormats, dataValidationRules, ...metadata} = document.sheets[id];
    if (Object.entries(metadata.hiddenRows ?? {}).some(([row, hidden]) => hidden && readSheetFilteredRows(document, id)?.[Number(row)]))
      warnings.add("dimensions-approximated", "Rows hidden both manually and by filters may lose their separate manual hiding state in XLSX.", metadata.name);
    const cells: Record<string, CellData> = {};
    for (const entry of snapshot.nonBlankCells(id, [{start: {row: 0, col: 0}, end: {row: metadata.gridRows - 1, col: metadata.gridCols - 1}}]))
      cells[cellKey(entry.row, entry.col)] = cell(entry.cell, id, entry.row, entry.col);
    for (const entry of [...authored, ...document.results.cells[id]]) {
      const key = cellKey(entry.row, entry.col);
      if (Object.hasOwn(cells, key)) continue;
      const value = snapshot.cell(id, entry);
      if (value) cells[key] = cell(value, id, entry.row, entry.col);
    }
    const filters = Object.entries(regions ?? {}).sort(([a], [b]) => a.localeCompare(b));
    const selected = filters.find(([, filter]) => filter.hasHeaders)?.[1];
    if (filters.length > 1) warnings.add("tables-and-filters", "Only the first worksheet filter with headers is exported; current row visibility is preserved.", metadata.name);
    if (filters.some(([, filter]) => !filter.hasHeaders)) warnings.add("tables-and-filters", "Headerless worksheet filters are exported as current row visibility without filter controls.", metadata.name);
    const filter = selected ? {range: {start: {...selected.range.start}, end: {...selected.range.end, row: selected.range.end.row - (selected.hasTotals ? 1 : 0)}},
      criteria: domainData(selected.criteria), ...(selected.sort ? {sort: domainData(selected.sort)} : {})} : undefined;
    const conditionalIds = new Set(conditionalFormats?.map(rule => rule.id));
    const validationIds = new Set(dataValidationRules?.map(rule => rule.id));
    sheets[id] = {...domainData(metadata) as Omit<Worksheet, "cells">, cells,
      borderEdges: Object.fromEntries(Object.entries(metadata.borderEdges).map(([key, edge]) => [key,
        Object.fromEntries(Object.entries(edge).filter(([, value]) => value !== undefined).map(([owner, value]) => [owner,
          {...value, style: {...value!.style, color: domainData(value!.style.color)}}]))])),
      filteredRows: {...readSheetFilteredRows(document, id)}, ...(filter ? {filters: filter as Worksheet["filters"]} : {}),
      ...(conditionalFormats ? {conditionalFormats: conditionalFormats.flatMap(rule => {
        const {formulaBindings, pivotFormulas, ...data} = rule;
        if (formulaBindings?.length && !pivotFormulas && !rule.scope && hasIndependentFormulaCondition(rule.condition))
          return exportBoundConditionalFormat(snapshot, id, domainData(data) as NonNullable<Worksheet["conditionalFormats"]>[number], conditionalIds, ruleBudget);
        if (formulaBindings?.length || pivotFormulas) warnings.add("conditional-formats", "Historical conditional-format formula bindings are exported using current expressions.", metadata.name);
        return [domainData(data) as NonNullable<Worksheet["conditionalFormats"]>[number]];
      })} : {}),
      ...(dataValidationRules ? {dataValidationRules: dataValidationRules.flatMap(rule => {
        const {formulaBindings, ...data} = rule;
        if (formulaBindings?.length && (validationFormulaBasis(rule.condition).anchored || rule.condition.kind === "list")) {
          const expanded = exportBoundValidation(snapshot, id, domainData(data) as NonNullable<Worksheet["dataValidationRules"]>[number], validationIds,
            formula => defineListName(formula, id), ruleBudget);
          if (expanded) return expanded;
        }
        if (formulaBindings?.length) warnings.add("data-validation", "Historical validation formula bindings are exported using current expressions.", metadata.name);
        return [domainData(data) as NonNullable<Worksheet["dataValidationRules"]>[number]];
      })} : {}),
    };
  }
  const tables: Record<string, SpreadsheetTable> = {};
  for (const [id, table] of Object.entries(document.tables)) {
    tables[id] = {...domainData(table) as SpreadsheetTable, columns: table.columns.map(column => {
      const {totalOverride, ...data} = column;
      if (!totalOverride) return domainData(data) as SpreadsheetTable["columns"][number];
      if (!table.showTotals) warnings.add("tables-and-filters", "A hidden table total override cannot be retained in XLSX.", sheets[table.sheetId].name);
      else if (column.total) warnings.add("tables-and-filters", "A table total override was exported as the current cell content instead of its underlying total definition.", sheets[table.sheetId].name);
      return {...domainData(data) as SpreadsheetTable["columns"][number], total: totalOverride.kind === "formula"
        ? {function: "none", customFormula: totalOverride.formula} : {function: "none"}};
    })};
  }
  const sheetObjects: Record<string, SheetObject> = {};
  for (const [id, object] of Object.entries(document.sheetObjects)) {
    if (object.kind === "chart" && object.chart) {
      let chart = object.chart;
      if (chart.source?.kind === "namedRange") {
        const source = chart.source, resolved = snapshot.staticNamedReference(object.sheetId, source.name, source.scope);
        if (resolved.status === "resolved" && resolved.areas.length === 1) {
          const area = resolved.areas[0];
          chart = {...chart, source: {kind: "range", sheetId: area.sheetId, range: area.range, orientation: source.orientation}};
          warnings.add("charts", "A named chart source was exported as its current cell range; its defined-name binding was not preserved.", sheets[object.sheetId].name);
        }
      }
      if (chart.series?.some(series => series.sourceLine)) {
        const definitions = snapshot.chartSeriesDefinitions(id)!;
        const series = chart.series.flatMap((spec, index) => {
          // Pie selects its authored first slot before reference resolution.
          if (chart.type === "pie" && index > 0) return [];
          if (!spec.sourceLine) return [spec];
          const source = resolveChartSeriesSource(spec, definitions.sourceSeries, chart.source?.orientation);
          if (!source?.valuesSource) {
            warnings.add("charts", "An unresolved chart source line was not exported.", sheets[object.sheetId].name);
            return [];
          }
          const {sourceLine: _line, ...presentation} = spec;
          return [{...presentation, valuesSource: source.valuesSource,
            ...(!spec.name && !spec.nameSource ? source.nameSource ? {nameSource: source.nameSource} : {name: source.name} : {})}];
        });
        chart = {...chart, series};
      }
      const references = [chart.source, chart.categorySource, ...(chart.series ?? []).flatMap(series => [series.valuesSource, series.xValuesSource, series.bubbleSizeSource])];
      if (references.some(reference => reference && "areas" in reference && reference.areas)) {
        warnings.add("charts", "A chart with disjoint range references was not exported.", sheets[object.sheetId].name); continue;
      }
      if (chart.source?.kind === "range" && chart.source.layout === "bubble" && chart.type !== "bubble") {
        const definitions = snapshot.chartSeriesDefinitions(id)!;
        const raw = definitions.sourceSeries ?? [];
        if ((chart.series ?? definitions.series).some(series => series.sourceIndex !== undefined && !raw.some(source => source.sourceIndex === series.sourceIndex))) {
          warnings.add("charts", "A chart with an unresolved retained source series was not exported.", sheets[object.sheetId].name); continue;
        }
        const series = (chart.series ?? definitions.series).map(series => {
          const source = raw.find(source => source.sourceIndex === series.sourceIndex);
          if (!source) return series;
          const {sourceIndex: _index, ...presentation} = series;
          return {...presentation, valuesSource: source.valuesSource,
            ...(!series.name && !series.nameSource ? source.nameSource ? {nameSource: source.nameSource} : {name: source.name} : {})};
        });
        const {source: _source, categorySource, ...rest} = chart;
        const categories = categorySource ?? definitions.sourceCategorySource;
        chart = {...rest, series, ...(categories ? {categorySource: categories} : {})};
      }
      sheetObjects[id] = domainData({...object, chart}) as SheetObject;
      continue;
    }
    sheetObjects[id] = domainData(object) as SheetObject;
  }
  const captures = new Map<string, XlsxPivotExportCapture>();
  const pivotTables: NonNullable<ParsedXlsxWorkbook["document"]["pivotTables"]> = {};
  for (const [id, owner] of Object.entries(document.pivotTables)) {
    const retained = document.results.pivots[id];
    if (!retained) throw new XlsxWorkbookFormatError("invalid-file", `Missing retained Pivot result for ${id}.`);
    const capture = domainData({source: retained.sourceSnapshot, definition: retained.definitionSnapshot, result: retained.result, layout: retained.layout, locale: retained.locale}) as XlsxPivotExportCapture;
    const source = document.pivotSources[owner.sourceId];
    if (source.refreshPolicy === "onSourceChange") {
      warnings.add("pivot-tables", "Automatic PivotTable refresh on source changes is not retained in XLSX.", sheets[owner.sheetId].name);
    }
    // Explicit region schemas can use an XLSX range only when physical headers
    // and contiguous columns describe exactly the same refreshable records.
    const data = source.kind === "region" ? source.dataRange : null;
    const rangeRegion = source.kind === "region" && data && source.headerRow === data.start.row - 1
      && source.fields.length === data.end.col - data.start.col + 1
      && source.fields.every((field, index) => field.sourceColumn === data.start.col + index
        && sheets[source.sheetId].cells[cellKey(source.headerRow!, field.sourceColumn)]?.value === field.name);
    const authoredSource = rangeRegion && source.kind === "region" && data
      ? {id: source.id, kind: "range" as const, revision: source.revision, refreshPolicy: source.refreshPolicy,
        sheetId: source.sheetId, range: {start: {row: source.headerRow!, col: data.start.col}, end: {...data.end}},
        fieldIds: source.fields.map(field => field.id)} : source;
    const capturedSource = capture.source.source;
    const currentTable = authoredSource?.kind === "table" && capturedSource.kind === "table"
      ? document.tables[authoredSource.tableId] : undefined;
    const currentSchema = authoredSource?.kind === "range" && (capturedSource.kind === "range" || rangeRegion)
      ? {fieldIds: authoredSource.fieldIds, sheetId: authoredSource.sheetId, range: authoredSource.range}
      : currentTable ? {fieldIds: currentTable.columns.map(column => column.id), sheetId: currentTable.sheetId, range: currentTable.range} : undefined;
    if (currentSchema) {
      // The refresh location/schema may change while a manual report retains
      // old records. Match cached values by field identity, never column index.
      const sameFields = currentSchema.fieldIds.length === capture.source.fields.length
        && currentSchema.fieldIds.every((field, index) => field === capture.source.fields[index].id);
      if (!sameFields) {
        const previousFields = new Map(capture.source.fields.map(field => [field.id, field]));
        const names = new Set(capture.source.fields.map(field => field.name.toUpperCase()));
        const fields = currentSchema.fieldIds.map((fieldId, index) => {
          const sourceColumn = currentSchema.range.start.col + index, previous = previousFields.get(fieldId);
          if (previous) return {...previous, sourceColumn};
          const value = currentTable?.columns[index].name
            ?? sheets[currentSchema.sheetId].cells[cellKey(currentSchema.range.start.row, sourceColumn)]?.value;
          let name = typeof value === "string" ? value.trim() : typeof value === "boolean" ? String(value).toUpperCase()
            : isNumericValue(value) ? numberBackend.toCanonicalString(value) : "";
          if (!name || names.has(name.toUpperCase())) {
            let suffix = index + 1;
            do {name = `Column ${suffix++}`;} while (names.has(name.toUpperCase()));
            warnings.add("pivot-tables", "A new Pivot source column with an empty, invalid or duplicate header uses a generated cache field name. Source cells and retained report values are unchanged.", sheets[owner.sheetId].name);
          }
          names.add(name.toUpperCase());
          return {id: fieldId, name, kind: "mixed" as const, sourceColumn};
        });
        capture.source = {...capture.source, fields,
          records: capture.source.records.map(record => Object.fromEntries(fields.map(field => [field.id, record[field.id] ?? null])))};
      }
      capture.source = {...capture.source, source: domainData(authoredSource) as typeof capturedSource};
    }
    captures.set(id, capture);
    pivotTables[id] = {...domainData(owner) as Omit<typeof pivotTables[string], "definition">,
      definition: createPersistedPivotDefinition(capture.definition), resultRevision: retained.resultRevision};
  }
  const {workbookName: _workbookName, ...settings} = document.settings;
  const mapped: ParsedXlsxWorkbook["document"] = {sheets, sheetOrder: [...document.sheetOrder], config: {...document.defaultGrid},
    ...settings, colorTheme: document.colorTheme, defaultTextColor: document.defaultTextColor, namedRanges: names, tables, sheetObjects, customColors: [...document.customColors], pivotTables,
    // Captured sources drive Pivot export. Disjoint sources are materialized.
    pivotSources: Object.fromEntries(Object.entries(document.pivotSources).filter(([, source]) => source.kind !== "region").map(([id, source]) => [id, domainData(source)])) as ParsedXlsxWorkbook["document"]["pivotSources"]};
  rewriteWorkbookQualifiedNames(mapped, document.settings.workbookName, warnings);
  mapRuntimeXlsxFormulas(mapped,input=>mapFormulaExpression(input,expression=>serializeSpreadsheetFormula(expression,{isFunctionName:snapshot.isFormulaFunction})));
  const exported = await serializeXlsxWorkbook(mapped, captures);
  warnings.addAll(exported.warnings);
  return {bytes: exported.bytes, warnings: warnings.values()};
}
