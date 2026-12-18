import {addFilterLossWarnings} from "./xlsx-codec-tables-filters";
import {planAttributeFilterRows} from "./runtime-xlsx-filter-snapshots";
import {captureEvaluationClock} from "@msheet/core/temporal";
import {planMapRuntimeXlsxFormulas,mapFormulaExpression} from "./runtime-xlsx-formulas";
import {normalizeSpreadsheetFormula} from "@msheet/xlsx";
import {compareFormulaResults} from "./runtime-xlsx-formula-results";
import {isError} from "@msheet/core/errors";
import {ownData} from "@msheet/core/owned-data";
import {createOwnedNumericBackend} from "@msheet/core/numeric";
import {cellKey, parseKey} from "@msheet/core/cell-address";
import type {CellData} from "@msheet/core/types";
import {captureWorkbookFormulaFunctionPacks, createCalculationBudget, resolveCalculationLimits, createWorkbookRuntime, readSheetFilterMode, prepareWorkbookImportLoad, preparedWorkbookLoadReader, preparedWorkbookLoadDocument, type WorkbookDocument, type WorkbookImportDocument, type WorkbookLoadOptions, type WorkbookSettings, type WorkbookOpenCheckpoints} from "@msheet/workbook-runtime";
import {readXlsx, XlsxWorkbookFormatError} from "@msheet/xlsx";
import {planMapDecodedXlsxWorkbook} from "./xlsx-codec";
import {mapRuntimeXlsxPivotCaptures} from "./runtime-xlsx-pivot-captures";
import {WarningBag} from "./xlsx-codec-shared";
import {planMapRuntimeXlsxLegacyCells} from "./runtime-xlsx-legacy-formulas";

export type RuntimeXlsxImportOptions = WorkbookLoadOptions & {
  importSettings?: Omit<Partial<WorkbookSettings>, "workbookName">;
};

type AuthoredCell = WorkbookDocument["sheets"][string]["cells"][number]["data"];
function authoredCell(cell: CellData): AuthoredCell {
  const {input, value, source, spill, richText, ...metadata} = cell;
  const stored = isError(value) ? {kind: "error" as const, type: value.type, message: value.message} : value;
  const content: AuthoredCell["content"] = spill?.kind === "child"
    ? {kind: "literal", input: "", value: null}
    : source?.kind === "formula" || source === undefined && input.startsWith("=")
      ? {kind: "formula", formula: input}
      : {kind: "literal", input, value: stored, ...(source === undefined ? {} : {source: source as Exclude<CellData["source"], {kind: "formula"}>})};
  if (content.kind === "literal" && content.source?.kind === "text" && typeof content.value === "string" && richText)
    return ownData({...metadata, content: {...content, runs: richText}});
  return ownData({...metadata, content});
}

/** Maps the established XLSX feature codec's data into a freshly calculated
 * runtime document. XLSX cached cells are not trusted as runtime semantic results.
 * Compatibility warnings from the feature codec are retained. */
export async function prepareRuntimeXlsxWorkbook(
  bytes: ArrayBuffer | Uint8Array,
  options: RuntimeXlsxImportOptions = {},
  evaluation: WorkbookImportDocument["evaluation"] = {...captureEvaluationClock(new Date(Date.now())), randomSeed: Math.floor(Math.random() * 4294967296)},
  checkpoints?: WorkbookOpenCheckpoints,
) {
  const {importSettings, ...loadOptions} = options;
  if (importSettings !== undefined && (!importSettings || typeof importSettings !== "object" || Array.isArray(importSettings))) {
    throw new TypeError("Regional import settings must be a record.");
  }
  if (importSettings && Object.hasOwn(importSettings, "workbookName")) throw new TypeError("Regional import settings cannot include workbookName.");
  // This function is also a public entry point independent of the adapter.
  // Own its calculation environment before the first asynchronous boundary.
  options = {...loadOptions,
    numericBackend: options.numericBackend === undefined ? undefined : createOwnedNumericBackend(options.numericBackend),
    calculationLimits: options.calculationLimits === undefined ? undefined : {...options.calculationLimits},
    capturedFormulaFunctionPacks: options.capturedFormulaFunctionPacks ?? (options.formulaFunctionPacks === undefined ? undefined : captureWorkbookFormulaFunctionPacks(options.formulaFunctionPacks)),
    formulaFunctionPacks: undefined};
  evaluation = {...evaluation};
  // Construction validates settings before decoding or emitting progress.
  const defaultRuntime = createWorkbookRuntime({...options, settings: importSettings}, () => {});
  const defaults = defaultRuntime.snapshot().document();
  defaultRuntime.dispose();
  const raw = await readXlsx(bytes, checkpoints);
  const phase = async (name: string) => {checkpoints?.onProgress?.(name); if (checkpoints?.yieldControl) await checkpoints.yieldControl();};
  const run = async <T>(plan: Generator<void, T, unknown>): Promise<T> => {
    try {
      let step = plan.next();
      while (!step.done) {if (checkpoints?.yieldControl) await checkpoints.yieldControl(); step = plan.next();}
      return step.value;
    } finally {plan.return(undefined as T);}
  };
  await phase("mapDecodedXlsxWorkbook");
  const decoded = await run(planMapDecodedXlsxWorkbook(raw));
  const mapped = decoded.document;
  await phase("formulaMapping");
  await run(planMapRuntimeXlsxFormulas(mapped,input=>mapFormulaExpression(input,expression=>normalizeSpreadsheetFormula(expression,{canonicalLocalCalls:true}))));
  const warnings = new WarningBag();
  warnings.addAll(decoded.warnings);
  await run(planMapRuntimeXlsxLegacyCells(raw, mapped, warnings));
  const capturedPivotSources = mapRuntimeXlsxPivotCaptures(raw.workbook, mapped, warnings);
  const defaultGrid = {rows: mapped.config?.rows ?? defaults.defaultGrid.rows, cols: mapped.config?.cols ?? defaults.defaultGrid.cols};
  await phase("mapAuthoredCells");
  const sheets: Record<string, Omit<WorkbookDocument["sheets"][string], "cells"> & {cells: {row: number; col: number; data: AuthoredCell}[]}> = {};
  for (const id of mapped.sheetOrder) {
    const {cells, filters, filterLoss: _filterLoss, filteredRows: _filtered, ...sheet} = mapped.sheets[id];
    const records: {row: number; col: number; data: AuthoredCell}[] = [];
    for (const [key, cell] of Object.entries(cells)) {
      records.push({...parseKey(key), data: authoredCell(cell)});
      if (records.length % 1024 === 0 && checkpoints?.yieldControl) await checkpoints.yieldControl();
    }
    sheets[id] = {...sheet, gridRows: sheet.gridRows ?? defaultGrid.rows, gridCols: sheet.gridCols ?? defaultGrid.cols,
      cells: records.sort((a, b) => a.row - b.row || a.col - b.col),
      ...(filters ? {filters: {default: {...filters, hiddenRows: {}, hasHeaders: true, hasTotals: false}}} : {})};
    if (checkpoints?.yieldControl) await checkpoints.yieldControl();
  }
  const pivotTables = Object.fromEntries(Object.entries(mapped.pivotTables ?? {}).map(([id, persisted]) => {
    const {resultRevision: _revision, definition: {schemaVersion: _schema, ...definition}, ...owner} = persisted;
    return [id, {...owner, definition}];
  }));
  // XLSX stores unconfigured total-row content in cells. Preserve direct edits
  // as explicit overrides instead of allowing the runtime to regenerate labels.
  const tables = Object.fromEntries(Object.entries(mapped.tables ?? {}).map(([id, mappedTable]) => {
    const {filterLoss: _filterLoss, ...table} = mappedTable;
    return [id, {...table,
      columns: table.columns.map(column => {
        if (!table.showTotals || column.total?.customFormula || column.total && column.total.function !== "none") return column;
        const source = mapped.sheets[table.sheetId].cells[cellKey(table.range.end.row, table.range.start.col + column.index)];
        const content = source ? authoredCell(source).content : {kind: "literal" as const, input: "", value: null};
        const label = column.index === 0 ? "Total" : "";
        const standard = content.kind === "literal" && content.input === label && content.value === (label || null)
          && (label ? content.source?.kind === "text" : content.source === undefined);
        return standard ? column : {...column, totalOverride: content};
      }),
    }];
  }));
  const source = {authored: {sheets, sheetOrder: mapped.sheetOrder, defaultGrid,
    settings: defaults.settings, colorTheme: mapped.colorTheme, defaultTextColor: mapped.defaultTextColor, namedRanges: mapped.namedRanges ?? {}, tables,
    sheetObjects: mapped.sheetObjects ?? {}, customColors: mapped.customColors ?? [],
    pivotSources: mapped.pivotSources ?? {}, pivotTables},
    retainedPivots: {}, capturedPivotSources, rebuildPivots: Object.keys(pivotTables).filter(id => !Object.hasOwn(capturedPivotSources, id)), reconcileTables: Object.keys(tables), evaluation};
  // Raw regions include unsupported owners that the codec omitted. They must
  // retain manual fallback even where a represented owner also owns the bit.
  const attributionBudget = createCalculationBudget(resolveCalculationLimits(options.calculationLimits));
  await phase("attributeFilterVisibility");
  for (const [index, id] of mapped.sheetOrder.entries()) {
    const manual = {...sheets[id].hiddenRows};
    const rawSheet = raw.workbook.sheets[index];
    const rangeFilter = sheets[id].filters?.default;
    const regions = [
      ...(rawSheet.autoFilter && (Object.keys(rangeFilter?.criteria ?? {}).length || mapped.sheets[id].filterLoss?.lossyColumns.size) ? [{filter: rangeFilter,
        complete: !!rangeFilter && mapped.sheets[id].filterLoss?.lossyColumns.size === 0,
        top: rawSheet.autoFilter.range.start.row + 1, bottom: rawSheet.autoFilter.range.end.row}] : []),
      ...(rawSheet.tables ?? []).filter(table => table.autoFilter).flatMap(rawTable => {
        const table = Object.values(tables).find(table => table.sheetId === id && table.name === rawTable.name);
        const filter = table?.filter;
        if (table && table.hasHeaders && !Object.keys(filter?.criteria ?? {}).length && !mapped.tables?.[table.id].filterLoss?.lossyColumns.size) return [];
        return [{filter, complete: !!filter && table?.style?.showHeaderRow !== false
          && mapped.tables?.[table.id].filterLoss?.lossyColumns.size === 0,
          top: rawTable.range.start.row + Number(rawTable.hasHeaders), bottom: rawTable.range.end.row - Number(rawTable.showTotals)}];
      }),
    ];
    await run(planAttributeFilterRows(Object.entries(mapped.sheets[id].filteredRows ?? {})
      .map(([row, hidden]) => ({index: Number(row), hidden})), regions, manual, attributionBudget));
    sheets[id] = {...sheets[id], hiddenRows: manual};
  }
  const imported = checkpoints ? await prepareWorkbookImportLoad(source, options, checkpoints) : prepareWorkbookImportLoad(source, options);
  if (imported.status !== "prepared") throw new XlsxWorkbookFormatError("invalid-file", imported.message);
  const preparedDocument = preparedWorkbookLoadReader(imported.prepared).document;
  addFilterLossWarnings(mapped, warnings, id => readSheetFilterMode(preparedDocument, id));
  compareFormulaResults(raw, preparedWorkbookLoadReader(imported.prepared), warnings);
  return {...imported, warnings: warnings.values()};
}

/** Document compatibility entry point over the sole prepared import path. */
export async function parseRuntimeXlsxWorkbook(...args: Parameters<typeof prepareRuntimeXlsxWorkbook>) {
  const imported = await prepareRuntimeXlsxWorkbook(...args);
  return {document: preparedWorkbookLoadDocument(imported.prepared), warnings: imported.warnings};
}
