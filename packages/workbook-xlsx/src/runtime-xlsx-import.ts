import {captureEvaluationClock} from "@msheet/core/temporal";
import {planMapRuntimeXlsxFormulas,mapFormulaExpression} from "./runtime-xlsx-formulas";
import {normalizeSpreadsheetFormula} from "@msheet/xlsx";
import {compareFormulaResults} from "./runtime-xlsx-formula-results";
import {isError} from "@msheet/core/errors";
import {ownData} from "@msheet/core/owned-data";
import {createOwnedNumericBackend} from "@msheet/core/numeric";
import {cellKey, parseKey} from "@msheet/core/cell-address";
import type {CellData} from "@msheet/core/types";
import {captureWorkbookFormulaFunctionPacks, createWorkbookRuntime, prepareWorkbookImportLoad, preparedWorkbookLoadReader, preparedWorkbookLoadDocument, type WorkbookDocument, type WorkbookImportDocument, type WorkbookLoadOptions, type WorkbookSettings, type WorkbookOpenCheckpoints} from "@msheet/workbook-runtime";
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
  const {input, value, source, spill, ...metadata} = cell;
  const stored = isError(value) ? {kind: "error" as const, type: value.type, message: value.message} : value;
  const content: AuthoredCell["content"] = spill?.kind === "child"
    ? {kind: "literal", input: "", value: null}
    : source?.kind === "formula" || source === undefined && input.startsWith("=")
      ? {kind: "formula", formula: input}
      : {kind: "literal", input, value: stored, ...(source === undefined ? {} : {source: source as Exclude<CellData["source"], {kind: "formula"}>})};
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
    const {cells, filters, filteredRows: _filtered, ...sheet} = mapped.sheets[id];
    const records: {row: number; col: number; data: AuthoredCell}[] = [];
    for (const [key, cell] of Object.entries(cells)) {
      records.push({...parseKey(key), data: authoredCell(cell)});
      if (records.length % 1024 === 0 && checkpoints?.yieldControl) await checkpoints.yieldControl();
    }
    sheets[id] = {...sheet, gridRows: sheet.gridRows ?? defaultGrid.rows, gridCols: sheet.gridCols ?? defaultGrid.cols,
      cells: records.sort((a, b) => a.row - b.row || a.col - b.col),
      ...(filters ? {filters: {default: {...filters, hasHeaders: true, hasTotals: false}}} : {})};
    if (checkpoints?.yieldControl) await checkpoints.yieldControl();
  }
  const pivotTables = Object.fromEntries(Object.entries(mapped.pivotTables ?? {}).map(([id, persisted]) => {
    const {resultRevision: _revision, definition: {schemaVersion: _schema, ...definition}, ...owner} = persisted;
    return [id, {...owner, definition}];
  }));
  // XLSX stores unconfigured total-row content in cells. Preserve direct edits
  // as explicit overrides instead of allowing the runtime to regenerate labels.
  const tables = Object.fromEntries(Object.entries(mapped.tables ?? {}).map(([id, table]) => [id, {...table,
    columns: table.columns.map(column => {
      if (!table.showTotals || column.total?.customFormula || column.total && column.total.function !== "none") return column;
      const source = mapped.sheets[table.sheetId].cells[cellKey(table.range.end.row, table.range.start.col + column.index)];
      const content = source ? authoredCell(source).content : {kind: "literal" as const, input: "", value: null};
      const label = column.index === 0 ? "Total" : "";
      const standard = content.kind === "literal" && content.input === label && content.value === (label || null)
        && (label ? content.source?.kind === "text" : content.source === undefined);
      return standard ? column : {...column, totalOverride: content};
    }),
  }]));
  const source = {authored: {sheets, sheetOrder: mapped.sheetOrder, defaultGrid,
    settings: defaults.settings, colorTheme: mapped.colorTheme, defaultTextColor: mapped.defaultTextColor, namedRanges: mapped.namedRanges ?? {}, tables,
    sheetObjects: mapped.sheetObjects ?? {}, customColors: mapped.customColors ?? [],
    pivotSources: mapped.pivotSources ?? {}, pivotTables},
    retainedPivots: {}, capturedPivotSources, rebuildPivots: Object.keys(pivotTables).filter(id => !Object.hasOwn(capturedPivotSources, id)), reconcileTables: Object.keys(tables), evaluation};
  // Recovery is monotonic: each additional import restores at least one of
  // the finite decoded hidden rows. Restored visibility can change a formula
  // used by another filter, so a single correction pass is insufficient.
  for (;;) {
    const imported = checkpoints ? await prepareWorkbookImportLoad(source, options, checkpoints) : prepareWorkbookImportLoad(source, options);
    if (imported.status !== "prepared") throw new XlsxWorkbookFormatError("invalid-file", imported.message);
    const reader = preparedWorkbookLoadReader(imported.prepared);
    const document = reader.document;
    let restoredManualRows = false;
    // XLSX has one hidden flag for both manual and filter visibility. Rows
    // marked hidden that pass the reconstructed filters must remain manually
    // hidden. Use calculated values, never potentially stale formula caches.
    for (const id of mapped.sheetOrder) {
      const manual = {...sheets[id].hiddenRows};
      for (const [row, hidden] of Object.entries(mapped.sheets[id].filteredRows ?? {})) {
        if (hidden && !manual[Number(row)] && !document.results.filteredRows[id]?.[Number(row)]) {
          manual[Number(row)] = true; restoredManualRows = true;
        }
      }
      sheets[id] = {...sheets[id], hiddenRows: manual};
    }
    if (!restoredManualRows) {
      compareFormulaResults(raw, reader, warnings);
      return {...imported, warnings: warnings.values()};
    }
    // Recalculate from corrected authored input before inspecting dependent
    // filters or publishing. Reuse the same clock/random and Pivot inputs.
  }
}

/** Document compatibility entry point over the sole prepared import path. */
export async function parseRuntimeXlsxWorkbook(...args: Parameters<typeof prepareRuntimeXlsxWorkbook>) {
  const imported = await prepareRuntimeXlsxWorkbook(...args);
  return {document: preparedWorkbookLoadDocument(imported.prepared), warnings: imported.warnings};
}
