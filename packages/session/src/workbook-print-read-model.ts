import {blocksTextOverflow} from "@msheet/core/cell-format";
import {isNumericValue} from "@msheet/core/numeric";
import {DEFAULT_COL_WIDTH, SHEET_TEXT_COLUMN_CAP} from "@msheet/core/spreadsheet-defaults";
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
export interface WorkbookPrintReadOptions {maxCells?: number; maxContextCells?: number}

export function getWorkbookPrintReadModel(snapshot: WorkbookSessionSnapshot, options: WorkbookPrintReadOptions = {}): Immutable<SpreadsheetPrintReadModel> {
  const maxCells = options.maxCells ?? 50_000;
  if (!Number.isSafeInteger(maxCells) || maxCells < 1) throw new RangeError("Print cell limit must be a positive integer.");
  const maxContextCells = options.maxContextCells ?? maxCells;
  if (!Number.isSafeInteger(maxContextCells) || maxContextCells < 1) throw new RangeError("Print context cell limit must be a positive integer.");
  const workbook = snapshot.workbook, scope = snapshot.printScope;
  const selectedSheets = scope === "workbook" ? workbook.sheets.filter(sheet => sheet.visibility === "visible")
    : workbook.sheets.filter(sheet => sheet.id === snapshot.activeSheetId);
  const document = workbook.document(), reports = workbook.pivotReports();
  let cellCount = 0, contextCellCount = 0;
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
    const readPrintCell = (coord: {row: number; col: number}): Immutable<SpreadsheetPrintCellReadModel> | undefined => {
      const read = getWorkbookCellReadModel(snapshot, coord, sheetId);
      if (read.isCovered) return undefined;
      if (read.isMerged) {
        if (!mergeHasVisibleAxes({start: read.bounds.topLeft, end: read.bounds.bottomRight}, hiddenRows, sheet.filteredRows, hiddenColumns)) return undefined;
      } else if (hiddenRows[coord.row] || hiddenColumns[coord.col] || sheet.filteredRows[coord.row]) return undefined;
      return {...coord, ...(read.defaultTextColor ? {defaultTextColor: read.defaultTextColor} : {}), text: read.display.text, hasContent: read.hasContent, textAlign: read.textAlign,
        ...(read.hidden ? {hidden: true} : {}), ...(isNumericValue(read.cell?.value) ? {isNumeric: true} : {}),
        ...(read.cell?.hyperlink ? {hyperlink: true} : {}), ...(read.cell?.format ? {format: read.cell.format} : {}),
        ...(read.pivotTableStyle ? {pivotTableStyle: read.pivotTableStyle} : {})};
    };
    const cells = [...candidates.values()].sort((a, b) => a.row - b.row || a.col - b.col)
      .flatMap(coord => {const cell = readPrintCell(coord); return cell ? [cell] : [];});
    const contextCoords = new Map<string, {row: number; col: number}>();
    for (const range of ranges) {
      for (const side of ["left", "right"] as const) {
        const start = side === "left" ? Math.max(0, range.start.col - SHEET_TEXT_COLUMN_CAP) : range.end.col + 1;
        const end = side === "left" ? range.start.col - 1 : Math.min(sheet.columns - 1, range.end.col + SHEET_TEXT_COLUMN_CAP);
        if (start > end) continue;
        // Sparse enumeration finds content (including spills/generated cells). Only
        // candidates inspected before the walk fills its slots receive presentation reads.
        const entries = workbook.nonBlankCells(sheetId, [{start: {row: range.start.row, col: start}, end: {row: range.end.row, col: end}}], Number.MAX_SAFE_INTEGER)
          .filter(({row, col, cell}) => !hiddenRows[row] && !sheet.filteredRows[row] && !hiddenColumns[col]
            && (sheet.columnWidths[col] ?? DEFAULT_COL_WIDTH) > 0 && cell.value !== null)
          .sort((a, b) => a.row - b.row || (side === "left" ? b.col - a.col : a.col - b.col));
        const counts = new Map<number, number>();
        for (const entry of entries) {
          const count = counts.get(entry.row) ?? 0;
          if (count >= (side === "left" ? 2 : 1)) continue;
          const read = getWorkbookCellReadModel(snapshot, entry, sheetId);
          if (!blocksTextOverflow({hasContent: read.hasContent, isMerged: read.isMerged, hidden: read.hidden,
            hasDataBar: Boolean(read.cell?.format?.dataBar), hasIconSet: Boolean(read.cell?.format?.iconSet)})) continue;
          counts.set(entry.row, count + 1);
          const key = `${entry.row},${entry.col}`;
          if (candidates.has(key) || contextCoords.has(key)) continue;
          if (++contextCellCount > maxContextCells) throw new RangeError(`Print preview exceeds ${maxContextCells} context cells. Choose a smaller print area.`);
          contextCoords.set(key, {row: entry.row, col: entry.col});
        }
      }
    }
    const contextCells = [...contextCoords.values()].sort((a, b) => a.row - b.row || a.col - b.col)
      .flatMap(coord => {const cell = readPrintCell(coord); return cell ? [cell] : [];});
    return {sheetId, sheetName: sheet.name, settings, regions, columnWidths: sheet.columnWidths,
      defaultRowHeight: sheet.defaultRowHeight, rowHeights: sheet.rowHeights, hiddenRows, hiddenColumns, filteredRows: sheet.filteredRows,
      rowLimit: sheet.rows, columnLimit: sheet.columns, borderEdges: workbook.resolvedBorders(sheetId), merges: sheet.merges,
      tables, cells, contextCells, sheetObjects: objects.filter(object => regions.some(region =>
        coordInPrintRegionOrTitles(object.anchor.cell.row, object.anchor.cell.col, region, settings)))
        .map(object => ({object, ...(object.kind === "chart" ? {chartData: workbook.chartData(object.id)} : {})})),
    };
  });
  const {activeSettings: _settings, enabled: _enabled, ...controls} = getWorkbookPrintControlsReadModel(snapshot);
  return ownData({...controls, sheets});
}
