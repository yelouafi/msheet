import {spansWholeAxis} from "@msheet/core/cell-address";
import {blocksTextOverflow, presentCellFormat} from "@msheet/core/cell-format";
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
import {getCellDisplayAlignment} from "./cell-display";
import {createPrintCenterAcrossIndex} from "./print-center-across-index";
import {coordInPrintRegionOrTitles, mergeIntersectsPrintRegionOrTitles, mergeHasVisibleAxes} from "./print-regions";

/** Print content includes cell/range presentation plus anchored worksheet content. */
function printContentExtent(snapshot: WorkbookSessionSnapshot, sheetId: string, within?: CellRange): RectBounds | null {
  const workbook = snapshot.workbook, used = workbook.usedRange(sheetId, within);
  const candidates = [
    ...(used ? [normalizeBounds(used)] : []),
    ...Object.values(workbook.tables).filter(table => table.sheetId === sheetId).map(table => normalizeBounds(table.range)),
    ...workbook.pivotReports().filter(report => report.sheetId === sheetId && report.range).map(report => normalizeBounds(report.range!)),
    ...workbook.objects(sheetId).map(object => ({topLeft: {...object.anchor.cell}, bottomRight: {...object.anchor.cell}})),
  ];
  const window = within && normalizeBounds(within);
  return candidates.reduce<RectBounds | null>((bounds, candidate) => {
    const next = window ? {
      topLeft: {row: Math.max(candidate.topLeft.row, window.topLeft.row), col: Math.max(candidate.topLeft.col, window.topLeft.col)},
      bottomRight: {row: Math.min(candidate.bottomRight.row, window.bottomRight.row), col: Math.min(candidate.bottomRight.col, window.bottomRight.col)},
    } : candidate;
    if (next.topLeft.row > next.bottomRight.row || next.topLeft.col > next.bottomRight.col) return bounds;
    return bounds ? unionBounds(bounds, next) : next;
  }, null);
}

function createPageLayoutReadModel(snapshot: WorkbookSessionSnapshot, sheetId: string) {
  const workbook = snapshot.workbook, sheet = workbook.sheet(sheetId), settings = getWorkbookPrintSettings(snapshot, sheetId);
  let regions: RectBounds[];
  // Up to MAX_PRINT_AREAS_PER_SHEET usedRange(within) scans per sheet read.
  if (settings.printArea?.length) regions = settings.printArea.map(area => {
    const bounds = normalizeBounds(area), rows = spansWholeAxis(area, "row"), cols = spansWholeAxis(area, "col");
    if (!rows && !cols) return bounds;
    const used = printContentExtent(snapshot, sheetId, area);
    return {topLeft: bounds.topLeft, bottomRight: {
      row: rows ? used?.bottomRight.row ?? bounds.topLeft.row : bounds.bottomRight.row,
      col: cols ? used?.bottomRight.col ?? bounds.topLeft.col : bounds.bottomRight.col,
    }};
  });
  else regions = [printContentExtent(snapshot, sheetId) ?? {topLeft: {row: 0, col: 0}, bottomRight: {row: 0, col: 0}}];
  return {sheetId, settings, regions, columnWidths: sheet.columnWidths, defaultRowHeight: sheet.defaultRowHeight, rowHeights: sheet.rowHeights,
    hiddenRows: {...sheet.hiddenRows, ...getWorksheetOutlineHiddenMap(sheet.rowGroups)},
    hiddenColumns: {...sheet.hiddenColumns, ...getWorksheetOutlineHiddenMap(sheet.columnGroups)},
    filteredRows: sheet.filteredRows, rowLimit: sheet.rows, columnLimit: sheet.columns};
}

/** Pagination needs sheet geometry and print semantics, without materializing cell text or chart data. */
export function getWorkbookPageLayoutReadModel(snapshot: WorkbookSessionSnapshot): Immutable<SpreadsheetPageLayoutReadModel> {
  return ownData(createPageLayoutReadModel(snapshot, snapshot.activeSheetId));
}

/** Bound preview materialization; an oversized preview fails whole, never truncates. */
export interface WorkbookPrintReadOptions {maxCells?: number; maxContextCells?: number}
const DEFAULT_MAX_PRINT_CELLS = 50_000;

export function getWorkbookPrintReadModel(snapshot: WorkbookSessionSnapshot, options: WorkbookPrintReadOptions = {}): Immutable<SpreadsheetPrintReadModel> {
  const maxCells = options.maxCells ?? DEFAULT_MAX_PRINT_CELLS;
  if (!Number.isSafeInteger(maxCells) || maxCells < 1) throw new RangeError("Print cell limit must be a positive integer.");
  const maxContextCells = options.maxContextCells ?? maxCells;
  if (!Number.isSafeInteger(maxContextCells) || maxContextCells < 1) throw new RangeError("Print context cell limit must be a positive integer.");
  const workbook = snapshot.workbook, scope = snapshot.printScope;
  const selectedSheets = scope === "workbook" ? workbook.sheets.filter(sheet => sheet.visibility === "visible")
    : workbook.sheets.filter(sheet => sheet.id === snapshot.activeSheetId);
  const document = workbook.document();
  let cellCount = 0, contextCellCount = 0;
  const sheets = selectedSheets.map(({id: sheetId}): Immutable<SpreadsheetPrintSheetReadModel> => {
    const sheet = workbook.sheet(sheetId), settings = getWorkbookPrintSettings(snapshot, sheetId);
    const tables = Object.values(workbook.tables).filter(table => table.sheetId === sheetId), objects = workbook.objects(sheetId);
    const page = createPageLayoutReadModel(snapshot, sheetId);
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
    // No public format-run index exists. Index the sparse authored records already
    // visited here. workbook-runtime/src/model/authored-cell-format.ts
    // decodeConcreteRuleFormat forbids CF from introducing centre-across.
    const centerAcrossCoordinates: {row: number; col: number}[] = [];
    // Authored records include blank cells that carry formatting or annotations.
    for (const {row, col, data} of document.sheets[sheetId].cells) {
      if (getCellDisplayAlignment({value: null, format: data.format}).centerAcrossSelection && !hiddenRows[row] && !sheet.filteredRows[row])
        centerAcrossCoordinates.push({row, col});
      if (regions.some(region => coordInPrintRegionOrTitles(row, col, region, settings))) include({row, col});
    }
    const centerAcrossIndex = createPrintCenterAcrossIndex(centerAcrossCoordinates);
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
      return {...coord, ...(read.textColor ? {textColor: read.textColor} : {}), ...(read.defaultTextColor ? {defaultTextColor: read.defaultTextColor} : {}), text: read.display.text, ...(read.display.fill ? {fill: read.display.fill} : {}), hasContent: read.hasContent, textAlign: read.textAlign,
        ...(read.display.runs && !read.hidden ? {runs: read.display.runs} : {}),
        ...(read.centerAcrossSelection ? {centerAcrossSelection: true as const} : {}),
        ...(read.hidden ? {hidden: true} : {}), ...(isNumericValue(read.cell?.value) ? {isNumeric: true} : {}),
        ...(read.cell?.hyperlink ? {hyperlink: true} : {}), ...(read.cell?.format ? {format: read.cell.format} : {}),
        ...(read.pivotTableStyle ? {pivotTableStyle: read.pivotTableStyle} : {})};
    };
    const cells = [...candidates.values()].sort((a, b) => a.row - b.row || a.col - b.col)
      .flatMap(coord => {const cell = readPrintCell(coord); return cell ? [cell] : [];});
    // The raw-run safety cap is independent of a smaller kept-cell allowance.
    // Only visible runs with a fill consume the shared maxCells counter below.
    const axisRuns = workbook.axisFormatRuns(sheetId, ranges, Math.max(DEFAULT_MAX_PRINT_CELLS, maxCells));
    if (axisRuns.exceeded) throw new RangeError(`Print preview exceeds ${maxCells} cells. Choose a smaller print area.`);
    const fillRuns = axisRuns.runs.flatMap(run => {
      if (hiddenRows[run.row] || sheet.filteredRows[run.row]) return [];
      const backgroundColor = presentCellFormat(run.format)?.bgColor;
      if (backgroundColor === undefined) return [];
      if (++cellCount > maxCells) throw new RangeError(`Print preview exceeds ${maxCells} cells. Choose a smaller print area.`);
      return [{row: run.row, startCol: run.startCol, endCol: run.endCol, backgroundColor}];
    });
    const contextCoords = new Map<string, {row: number; col: number}>();
    const includeContext = (coord: {row: number; col: number}) => {
      const key = `${coord.row},${coord.col}`;
      if (candidates.has(key) || contextCoords.has(key)) return;
      if (++contextCellCount > maxContextCells) throw new RangeError(`Print preview exceeds ${maxContextCells} context cells. Choose a smaller print area.`);
      contextCoords.set(key, {row: coord.row, col: coord.col});
    };
    const visibleColumn = (col: number) => !hiddenColumns[col] && (sheet.columnWidths[col] ?? DEFAULT_COL_WIDTH) > 0;
    const carryFollowers = (row: number, first: number, last: number) => {
      for (let col = first; col <= Math.min(sheet.columns - 1, last); col++) {
        if (!visibleColumn(col)) continue;
        if (!centerAcrossIndex.hasColumn(row, col)) break;
        const read = getWorkbookCellReadModel(snapshot, {row, col}, sheetId);
        if (!read.centerAcrossSelection || read.isMerged || read.hasContent) break;
        includeContext({row, col});
      }
    };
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
        const contentByRow = new Map<number, number[]>();
        for (const entry of entries) {
          const count = counts.get(entry.row) ?? 0;
          if (count >= (side === "left" ? 2 : 1)) continue;
          const read = getWorkbookCellReadModel(snapshot, entry, sheetId);
          if (!blocksTextOverflow({hasContent: read.hasContent, isMerged: read.isMerged, hidden: read.hidden,
            hasDataBar: Boolean(read.cell?.format?.dataBar), hasIconSet: Boolean(read.cell?.format?.iconSet)})) continue;
          counts.set(entry.row, count + 1);
          contentByRow.set(entry.row, [...(contentByRow.get(entry.row) ?? []), entry.col]);
          includeContext(entry);
        }
        for (const row of centerAcrossIndex.rowsBetween(range.start.row, range.end.row)) {
          // The two left content cells retain the preceding run too: it may
          // block overflow from the nearer content cell into the print window.
          for (const owner of contentByRow.get(row) ?? []) {
            const read = getWorkbookCellReadModel(snapshot, {row, col: owner}, sheetId);
            if (read.centerAcrossSelection && !read.isMerged)
              carryFollowers(row, owner + 1, Math.min(side === "left" ? end : sheet.columns - 1, owner + SHEET_TEXT_COLUMN_CAP - 1));
          }
          if (side !== "right") continue;
          let boundary = range.end.col;
          const first = Math.max(range.start.col, boundary - SHEET_TEXT_COLUMN_CAP + 1);
          while (boundary >= first && !visibleColumn(boundary)) boundary--;
          if (boundary < first || !centerAcrossIndex.hasColumn(row, boundary)) continue;
          const lastCell = getWorkbookCellReadModel(snapshot, {row, col: boundary}, sheetId);
          if (!lastCell.centerAcrossSelection || lastCell.isMerged) continue;
          // A boundary follower may have its owner inside or left of the area.
          // Recover that owner through the same bounded, unbroken stretch so
          // the physical cap is owner-relative, just like the canvas resolver.
          let owner = lastCell.hasContent ? boundary : undefined;
          for (let col = boundary - 1; owner === undefined && col >= Math.max(0, boundary - SHEET_TEXT_COLUMN_CAP + 1); col--) {
            if (!visibleColumn(col)) continue;
            if (!centerAcrossIndex.hasColumn(row, col)) break;
            const read = getWorkbookCellReadModel(snapshot, {row, col}, sheetId);
            if (!read.centerAcrossSelection || read.isMerged) break;
            if (read.hasContent) owner = col;
          }
          // With no owner, keep the bounded right stretch as context; the
          // renderer decides ownership. Never collect ownerless left blanks.
          carryFollowers(row, start, owner === undefined ? end : owner + SHEET_TEXT_COLUMN_CAP - 1);
        }
      }
    }
    const contextCells = [...contextCoords.values()].sort((a, b) => a.row - b.row || a.col - b.col)
      .flatMap(coord => {const cell = readPrintCell(coord); return cell ? [cell] : [];});
    return {sheetId, sheetName: sheet.name, settings, regions, columnWidths: sheet.columnWidths,
      defaultRowHeight: sheet.defaultRowHeight, rowHeights: sheet.rowHeights, hiddenRows, hiddenColumns, filteredRows: sheet.filteredRows,
      rowLimit: sheet.rows, columnLimit: sheet.columns, borderEdges: workbook.resolvedBorders(sheetId), merges: sheet.merges,
      tables, cells, fillRuns, contextCells, sheetObjects: objects.filter(object => regions.some(region =>
        coordInPrintRegionOrTitles(object.anchor.cell.row, object.anchor.cell.col, region, settings)))
        .map(object => ({object, ...(object.kind === "chart" ? {chartData: workbook.chartData(object.id)} : {})})),
    };
  });
  const {activeSettings: _settings, enabled: _enabled, ...controls} = getWorkbookPrintControlsReadModel(snapshot);
  return ownData({...controls, sheets});
}
