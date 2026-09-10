import {isError} from "@msheet/core/errors";
import {ownData} from "@msheet/core/owned-data";
import {cellKey, parseKey} from "@msheet/core/cell-address";
import type {CellData} from "@msheet/core/types";
import {createWorkbookRuntime, importWorkbookRuntime, type WorkbookDocument, type WorkbookLoadOptions} from "@msheet/workbook-runtime";
import {XlsxWorkbookFormatError} from "@msheet/xlsx";
import {parseXlsxWorkbook} from "./xlsx-codec";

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
export async function parseRuntimeXlsxWorkbook(
  bytes: ArrayBuffer | Uint8Array,
  options: WorkbookLoadOptions = {},
  evaluation: WorkbookDocument["results"]["evaluation"] = {time: Date.now(), randomSeed: Math.floor(Math.random() * 4294967296)},
) {
  const decoded = await parseXlsxWorkbook(bytes);
  const mapped = decoded.document;
  const defaults = createWorkbookRuntime(options, () => {}).snapshot().document();
  const defaultGrid = {rows: mapped.config?.rows ?? defaults.defaultGrid.rows, cols: mapped.config?.cols ?? defaults.defaultGrid.cols};
  const sheets = Object.fromEntries(mapped.sheetOrder.map(id => {
    const {cells, filters, filteredRows: _filtered, ...sheet} = mapped.sheets[id];
    return [id, {...sheet, gridRows: sheet.gridRows ?? defaultGrid.rows, gridCols: sheet.gridCols ?? defaultGrid.cols,
      cells: Object.entries(cells).map(([key, cell]) => ({...parseKey(key), data: authoredCell(cell)}))
        .sort((a, b) => a.row - b.row || a.col - b.col),
      ...(filters ? {filters: {default: {...filters, hasHeaders: true, hasTotals: false}}} : {}),
    }];
  }));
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
  const imported = importWorkbookRuntime({authored: {sheets, sheetOrder: mapped.sheetOrder, defaultGrid,
    settings: defaults.settings, namedRanges: mapped.namedRanges ?? {}, tables,
    sheetObjects: mapped.sheetObjects ?? {}, customColors: mapped.customColors ?? [],
    pivotSources: mapped.pivotSources ?? {}, pivotTables},
    retainedPivots: {}, rebuildPivots: Object.keys(pivotTables), reconcileTables: Object.keys(tables), evaluation}, options, () => {});
  if (imported.status !== "loaded") throw new XlsxWorkbookFormatError("invalid-file", imported.message);
  return {document: imported.runtime.snapshot().document(), warnings: decoded.warnings};
}
