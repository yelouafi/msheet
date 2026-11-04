import {normalizeBounds, unionBounds, type RectBounds} from "@msheet/core/bounds";
import {ownData, type Immutable} from "@msheet/core/owned-data";
import {getWorksheetOutlineHiddenMap} from "@msheet/core/worksheet-outline";
import type {CellRange} from "@msheet/core/types";
import type {SpreadsheetPrintReadModel, SpreadsheetPrintSheetReadModel, SpreadsheetPrintCellReadModel, SpreadsheetPageLayoutReadModel} from "./print-read-model";
import type {WorkbookSessionSnapshot} from "./workbook-session";
import {getWorkbookPrintSettings} from "./workbook-print-settings";
import {getWorkbookPrintControlsReadModel} from "./workbook-print-controls";
import {getWorkbookCellReadModel} from "./workbook-cell-read-model";
import {coordInPrintRegionOrTitles, mergeIntersectsPrintRegionOrTitles, mergeHasVisibleAxes} from "./print-regions";

function createPageLayoutReadModel(snapshot: WorkbookSessionSnapshot, sheetId: string, reports: ReturnType<WorkbookSessionSnapshot["workbook"]["pivotReports"]>) {
  const workbook = snapshot.workbook, sheet = workbook.sheet(sheetId), settings = getWorkbookPrintSettings(snapshot, sheetId);
  const tables = Object.values(workbook.tables).filter(table => table.sheetId === sheetId), objects = workbook.objects(sheetId);
  let regions: RectBounds[];
  if (settings.printArea?.length) regions = settings.printArea.map(normalizeBounds);
  else {
    const used = workbook.usedRange(sheetId);
    const candidates = [
      ...(used ? [normalizeBounds(used)] : []), ...tables.map(table => normalizeBounds(table.range)),
      ...reports.filter(report => report.sheetId === sheetId && report.range).map(report => normalizeBounds(report.range!)),
      ...objects.map(object => ({topLeft: {...object.anchor.cell}, bottomRight: {...object.anchor.cell}})),
    ];
    regions = [candidates.reduce<RectBounds | null>((bounds, next) => bounds ? unionBounds(bounds, next) : next, null)
      ?? {topLeft: {row: 0, col: 0}, bottomRight: {row: 0, col: 0}}];
  }
  return {sheetId, settings, regions, columnWidths: sheet.columnWidths, defaultRowHeight: sheet.defaultRowHeight, rowHeights: sheet.rowHeights,
    hiddenRows: {...sheet.hiddenRows, ...getWorksheetOutlineHiddenMap(sheet.rowGroups)},
    hiddenColumns: {...sheet.hiddenColumns, ...getWorksheetOutlineHiddenMap(sheet.columnGroups)},
    filteredRows: sheet.filteredRows, rowLimit: sheet.rows, columnLimit: sheet.columns};
}

/** Pagination needs sheet geometry and print semantics, without materializing cell text or chart data. */
export function getWorkbookPageLayoutReadModel(snapshot: WorkbookSessionSnapshot): Immutable<SpreadsheetPageLayoutReadModel> {
  return ownData(createPageLayoutReadModel(snapshot, snapshot.activeSheetId, snapshot.workbook.pivotReports()));
}

/** Bound preview materialization; an oversized preview fails whole, never truncates. */
export interface WorkbookPrintReadOptions {maxCells?: number}

export function getWorkbookPrintReadModel(snapshot: WorkbookSessionSnapshot, options: WorkbookPrintReadOptions = {}): Immutable<SpreadsheetPrintReadModel> {
  const maxCells = options.maxCells ?? 50_000;
  if (!Number.isSafeInteger(maxCells) || maxCells < 1) throw new RangeError("Print cell limit must be a positive integer.");
  const workbook = snapshot.workbook, scope = snapshot.printScope;
  const selectedSheets = scope === "workbook" ? workbook.sheets.filter(sheet => sheet.visibility === "visible")
    : workbook.sheets.filter(sheet => sheet.id === snapshot.activeSheetId);
  const document = workbook.document(), reports = workbook.pivotReports();
  let cellCount = 0;
  const sheets = selectedSheets.map(({id: sheetId}): Immutable<SpreadsheetPrintSheetReadModel> => {
    const sheet = workbook.sheet(sheetId), settings = getWorkbookPrintSettings(snapshot, sheetId);
    const tables = Object.values(workbook.tables).filter(table => table.sheetId === sheetId), objects = workbook.objects(sheetId);
    const page = createPageLayoutReadModel(snapshot, sheetId, reports);
    const regions = scope === "selection" ? snapshot.selection.ranges.map(normalizeBounds) : page.regions;
    const {hiddenRows, hiddenColumns} = page;
    // Cross repeat titles with each region, including the repeat-row/column corner.
    const ranges: CellRange[] = regions.flatMap(region => {
      const rows = [{start: region.topLeft.row, end: region.bottomRight.row}, ...(settings.repeatRows ? [settings.repeatRows] : [])];
      const cols = [{start: region.topLeft.col, end: region.bottomRight.col}, ...(settings.repeatColumns ? [settings.repeatColumns] : [])];
      return rows.flatMap(row => cols.map(col => ({start: {row: row.start, col: col.start}, end: {row: row.end, col: col.end}})));
    });
    const candidates = new Map<string, {row: number; col: number}>();
    const include = (coord: {row: number; col: number}) => {
      const key = `${coord.row},${coord.col}`;
      if (candidates.has(key)) return;
      if (++cellCount > maxCells) throw new RangeError(`Print preview exceeds ${maxCells} cells. Choose a smaller print area.`);
      candidates.set(key, coord);
    };
    // Authored records include blank cells that carry formatting or annotations.
    for (const {row, col} of document.sheets[sheetId].cells) {
      if (regions.some(region => coordInPrintRegionOrTitles(row, col, region, settings))) include({row, col});
    }
    // Nonblank reads include spills and generated pivot cells without dense grid walks.
    for (const {row, col} of workbook.nonBlankCells(sheetId, ranges, maxCells)) include({row, col});
    for (const merge of Object.values(sheet.merges)) {
      if (regions.some(region => mergeIntersectsPrintRegionOrTitles(merge, region, settings))) include({...merge.start});
    }
    const cells: Immutable<SpreadsheetPrintCellReadModel>[] = [];
    for (const coord of [...candidates.values()].sort((a, b) => a.row - b.row || a.col - b.col)) {
      const read = getWorkbookCellReadModel(snapshot, coord, sheetId);
      if (read.isCovered) continue;
      if (read.isMerged) {
        if (!mergeHasVisibleAxes({start: read.bounds.topLeft, end: read.bounds.bottomRight}, hiddenRows, sheet.filteredRows, hiddenColumns)) continue;
      } else if (hiddenRows[coord.row] || hiddenColumns[coord.col] || sheet.filteredRows[coord.row]) continue;
      cells.push({...coord, ...(read.defaultTextColor ? {defaultTextColor: read.defaultTextColor} : {}), text: read.display.text, hasContent: read.hasContent, textAlign: read.textAlign,
        ...(read.cell?.hyperlink ? {hyperlink: true} : {}), ...(read.cell?.format ? {format: read.cell.format} : {}),
        ...(read.pivotTableStyle ? {pivotTableStyle: read.pivotTableStyle} : {})});
    }
    return {sheetId, sheetName: sheet.name, settings, regions, columnWidths: sheet.columnWidths,
      defaultRowHeight: sheet.defaultRowHeight, rowHeights: sheet.rowHeights, hiddenRows, hiddenColumns, filteredRows: sheet.filteredRows,
      rowLimit: sheet.rows, columnLimit: sheet.columns, borderEdges: workbook.resolvedBorders(sheetId), merges: sheet.merges,
      tables, cells, sheetObjects: objects.filter(object => regions.some(region =>
        coordInPrintRegionOrTitles(object.anchor.cell.row, object.anchor.cell.col, region, settings)))
        .map(object => ({object, ...(object.kind === "chart" ? {chartData: workbook.chartData(object.id)} : {})})),
    };
  });
  const {activeSettings: _settings, enabled: _enabled, ...controls} = getWorkbookPrintControlsReadModel(snapshot);
  return ownData({...controls, sheets});
}
