import {importCellTextRuns} from "./xlsx-cell-text-runs";
import {resolveAuthoredCellFormat} from "@msheet/core/axis-formats";
import {axisImportWork, importAxisFormats, exportColumnFormats, axisStyleIndex, publishAxisExportLosses} from "./xlsx-codec-axis-formats";
import {planMapRuntimeXlsxFormulas, renameXlsxSheetReferences} from "./runtime-xlsx-formulas";
import {fixedPivotStyle} from "./xlsx-pivot-style";
import {exportNumberFormat} from "./xlsx-codec-number-formats";
import type {XlsxCoreConcreteStyleRecord} from "@msheet/xlsx";
import {fixedTableStyle} from "./xlsx-table-style";
import {hasExternalDefinedNameReference} from "./defined-name-external-reference";
import { getOwnerCellForBorderEdge, parseBorderEdgeKey } from "@msheet/core/borders";
import { cellKey, colToLetter, labelToCoord, parseKey, spansWholeAxis, MAX_ROWS, MAX_COLS } from "@msheet/core/cell-address";
import {
  normalizeDocumentColor,
  normalizeDocumentCustomColors,
} from "@msheet/core/document-colors";
import {
  getNamedRangeScope,
  getNamedRangeStorageKey,
  isValidNamedRangeName,
  resolveNamedRange,
} from "@msheet/core/named-ranges";
import { DEFAULT_COLS, DEFAULT_ROWS, MIN_ROW_HEIGHT, WORKSHEET_ZOOM_DEFAULT, normalizeWorksheetZoom } from "@msheet/core/spreadsheet-defaults";
import type {
  CellData,
  CellRange,
  CellHyperlink,
  NamedRange,
  Worksheet,
  WorksheetOutlineGroup,
} from "@msheet/core/types";
import {normalizeWorksheetPrintSettings} from "@msheet/core/print-settings";
import {normalizeWorksheetProtection} from "@msheet/core/protection";
import type {XlsxBridgeDocument, XlsxBridgeWorksheet} from "./xlsx-bridge-document";
import {
  normalizeSpreadsheetFormula,
  readXlsx,
  serializeSpreadsheetFormula,
  XlsxWorkbookFormatError,
  writeXlsx,
  type XlsxCompatibilityWarning,
  type XlsxCoreBorderRecord,
  type XlsxCoreCellRecord,
  type XlsxCoreDateSystem,
  type XlsxCoreDefinedNameRecord,
  type XlsxCoreHyperlinkRecord,
  type XlsxCorePivotTableRecord,
  type XlsxCorePrintSettingsRecord,
  type XlsxCoreProtectionRecord,
  type XlsxCoreStyleRecord,
  type XlsxCoreTableRecord,
  type XlsxCoreFontRecord,
  type XlsxCoreWorkbookRecord,
  type XlsxCoreWorksheetRecord,
} from "@msheet/xlsx";
import {
  CoreCommentPersonRegistry,
  CoreDifferentialStyleRegistry,
  CoreStyleRegistry,
  addUnsupportedExportWarnings,
  applyCoreNotesToState,
  applyImportedAutomaticFontColors,
  applyCoreThreadedCommentsToState,
  cellReferenceForMessage,
  cellToCoreStyle,
  materializeInheritedFontColor,
  coreCellToCellData,
  coreStyleToCellFormat,
  coreConditionalFormatsToState,
  excelColumnWidthToPixels,
  excelRowHeightToPixels,
  exportCellBorder,
  importCellBorders,
  pixelsToExcelColumnWidth,
  pixelsToExcelRowHeight,
  stateCellToCore,
  stateConditionalFormatsToCore,
  stateNotesToCore,
  stateThreadedCommentsToCore,
} from "./xlsx-codec-cells-styles";
import {
  coreChartsToState,
  coreImagesToState,
  stateChartsToCore,
  stateImagesToCore,
} from "./xlsx-codec-charts-images";
import {
  corePivotsToState,
  pivotCoreValue,
  statePivotsToCore,
  type CorePivotMaterializedCell,
  type PreparedPivotExport,
  type XlsxPivotExportCapture,
} from "./xlsx-codec-pivots";
import {
  MAX_XLSX_COLUMNS,
  MAX_XLSX_HYPERLINK_CELLS,
  MAX_XLSX_NAMED_RANGE_CELLS,
  MAX_XLSX_ROWS,
  WarningBag,
  XlsxNameSet,
  quoteExcelSheetName,
} from "./xlsx-codec-shared";
import {
  coreAutoFilterToState,
  coreTablesToState,
  createHiddenInFilePredicate,
  stateAutoFilterToCore,
  stateTableToCore,
} from "./xlsx-codec-tables-filters";
import {
  absoluteSelectionRangeReference,
  coreDataValidationsToState,
  parseDataValidationRangeSource,
  stateDataValidationsToCore,
} from "./xlsx-codec-validations";

export interface ParsedXlsxWorkbook {
  document: XlsxBridgeDocument;
  /** @deprecated Use document. */
  state: XlsxBridgeDocument;
  warnings: XlsxCompatibilityWarning[];
}

export interface SerializedXlsxWorkbook {
  bytes: Uint8Array;
  warnings: XlsxCompatibilityWarning[];
}

function xlsxPrintSettingsToWorkbook(
  source: XlsxCorePrintSettingsRecord | undefined,
) {
  return normalizeWorksheetPrintSettings(source
    ? {
        ...source,
        printArea: source.printArea?.map((range) => ({
          start: { ...range.start },
          end: { ...range.end },
        })),
        manualRowBreaks: source.manualRowBreaks ? [...source.manualRowBreaks] : undefined,
        manualColumnBreaks: source.manualColumnBreaks
          ? [...source.manualColumnBreaks]
          : undefined,
        headerFooter: source.headerFooter
          ? {
              header: source.headerFooter.header
                ? { ...source.headerFooter.header }
                : undefined,
              footer: source.headerFooter.footer
                ? { ...source.headerFooter.footer }
                : undefined,
            }
          : undefined,
      }
    : undefined);
}

function xlsxProtectionToWorkbook(
  source: XlsxCoreProtectionRecord | undefined,
) {
  return normalizeWorksheetProtection(source
    ? {
        permissions: { ...source.permissions },
        verifier: source.verifier ? { ...source.verifier } : undefined,
        editableRanges: source.editableRanges?.map((range) => ({
          name: range.name,
          ranges: range.ranges.map((area) => ({
            start: { ...area.start },
            end: { ...area.end },
          })),
          access: range.access.kind === "password"
            ? { kind: "password", verifier: { ...range.access.verifier } }
            : { kind: "open" },
        })),
      }
    : undefined);
}

function coreHyperlinkToState(
  record: XlsxCoreHyperlinkRecord,
  currentSheetId: string,
  sheets: Readonly<Record<string, Worksheet>>,
  namedRanges: Record<string, NamedRange>,
  warnings: WarningBag,
  sheetName: string,
): CellHyperlink | null {
  const metadata = {
    ...(record.tooltip !== undefined ? { tooltip: record.tooltip } : {}),
    ...(record.display !== undefined ? { display: record.display } : {}),
  };
  if (record.externalTarget) {
    return {
      kind: "external",
      target: record.externalTarget,
      ...(record.location !== undefined ? { location: record.location } : {}),
      ...metadata,
    };
  }
  const location = record.location?.trim().replace(/^#/, "");
  if (!location) return null;
  const range = parseDataValidationRangeSource(location, currentSheetId, sheets);
  if (range) return { ...range, ...metadata };
  if (isValidNamedRangeName(location)) {
    const resolved = resolveNamedRange(namedRanges, location, currentSheetId);
    return {
      kind: "namedRange",
      name: resolved?.name ?? location,
      ...metadata,
    };
  }
  warnings.add(
    "hyperlinks",
    "A worksheet hyperlink with an unsupported internal location was not imported.",
    sheetName,
  );
  return null;
}

function applyCoreHyperlinksToState(
  records: readonly XlsxCoreHyperlinkRecord[],
  currentSheetId: string,
  sheets: Readonly<Record<string, Worksheet>>,
  namedRanges: Record<string, NamedRange>,
  warnings: WarningBag,
  sheetName: string,
): void {
  const sheet = sheets[currentSheetId];
  if (!sheet) return;
  let expandedCellCount = 0;
  for (const record of records) {
    const hyperlink = coreHyperlinkToState(
      record,
      currentSheetId,
      sheets,
      namedRanges,
      warnings,
      sheetName,
    );
    if (!hyperlink) continue;
    const endRow = record.range.end.row === MAX_ROWS - 1
      ? Math.min(record.range.end.row, sheet.gridRows! - 1) : record.range.end.row;
    const endCol = record.range.end.col === MAX_COLS - 1
      ? Math.min(record.range.end.col, sheet.gridCols! - 1) : record.range.end.col;
    if (endRow < record.range.end.row || endCol < record.range.end.col) {
      warnings.add(
        "hyperlinks",
        "Hyperlinks covering whole rows or columns were applied only to cells inside the imported grid.",
        sheetName,
      );
    }
    const cellCount = (endRow - record.range.start.row + 1)
      * (endCol - record.range.start.col + 1);
    expandedCellCount += cellCount;
    if (expandedCellCount > MAX_XLSX_HYPERLINK_CELLS) {
      throw new XlsxWorkbookFormatError(
        "file-too-large",
        "Worksheet hyperlinks exceed the supported cell expansion limit.",
      );
    }
    for (let row = record.range.start.row; row <= endRow; row += 1) {
      for (let col = record.range.start.col; col <= endCol; col += 1) {
        const key = cellKey(row, col);
        const existing = sheet.cells[key];
        sheet.cells[key] = {
          ...(existing ?? { input: "", value: null }),
          hyperlink: hyperlink.kind === "range"
            ? {
                ...hyperlink,
                range: {
                  start: { ...hyperlink.range.start },
                  end: { ...hyperlink.range.end },
                },
              }
            : { ...hyperlink },
        };
      }
    }
  }
}

/** CF/DV fragments can be split between rules (and families). Only connected
 * coverage with the exact same cross span can inherit an edge endpoint. */
function finiteRuleExtent(ranges: readonly CellRange[], axis: "row" | "col", limit: number): number {
  const cross = axis === "row" ? "col" : "row";
  const groups = new Map<string, CellRange[]>();
  for (const range of ranges) {
    const key = `${range.start[cross]}:${range.end[cross]}`;
    const group = groups.get(key);
    if (group) group.push(range);
    else groups.set(key, [range]);
  }
  let extent = 0;
  for (const group of groups.values()) {
    group.sort((a, b) => a.start[axis] - b.start[axis] || a.end[axis] - b.end[axis]);
    let end = -1;
    for (const range of group) {
      if (range.start[axis] > end + 1) {
        if (end !== limit - 1) extent = Math.max(extent, end + 1);
        end = range.end[axis];
      } else end = Math.max(end, range.end[axis]);
    }
    if (end !== limit - 1) extent = Math.max(extent, end + 1);
  }
  return extent;
}

function* coreWorksheetToWorksheet(
  source: XlsxCoreWorksheetRecord,
  sheetId: string,
  warnings: WarningBag,
  styles: readonly XlsxCoreStyleRecord[],
  differentialStyles: readonly XlsxCoreConcreteStyleRecord[],
  dateSystem: XlsxCoreDateSystem,
  automaticAxisFontStyles: ReadonlySet<number>,
  colorTheme?: XlsxCoreWorkbookRecord["colorTheme"],
): Generator<void, XlsxBridgeWorksheet, unknown> {
  const tabColor = normalizeDocumentColor(source.tabColor);
  const cells: Record<string, CellData> = {};
  const axes = importAxisFormats(source, styles, warnings, automaticAxisFontStyles);
  let maxRow = 0;
  let maxCol = 0;
  const borderRecords: Array<readonly [XlsxCoreCellRecord, XlsxCoreBorderRecord | undefined]> = [];
  let work = 0;
  for (const cell of source.cells) {
    if (++work % 1024 === 0) yield;
    const style = styles[cell.styleIndex ?? 0] ?? {};
    let data = coreCellToCellData(cell, warnings, source.name, style, dateSystem);
    const axisBase = resolveAuthoredCellFormat(undefined, axes.rowFormats, axes.columnFormats, cell.row, cell.col);
    if (data?.format === undefined && axisBase && Object.keys(axisBase).length)
      data = {...(data ?? {input: "", value: null}), format: {}};
    if (data) cells[cellKey(cell.row, cell.col)] = data;
    borderRecords.push([cell, style.border]);
    maxRow = Math.max(maxRow, cell.row + 1);
    maxCol = Math.max(maxCol, cell.col + 1);
  }
  const merges = Object.fromEntries(source.merges.map((merge) => {
    maxRow = Math.max(maxRow, merge.end.row + 1);
    maxCol = Math.max(maxCol, merge.end.col + 1);
    return [cellKey(merge.start.row, merge.start.col), merge];
  }));
  if (source.autoFilter) {
    maxRow = Math.max(maxRow, source.autoFilter.range.end.row + 1);
    maxCol = Math.max(maxCol, source.autoFilter.range.end.col + 1);
  }
  for (const table of source.tables ?? []) {
    maxRow = Math.max(maxRow, table.range.end.row + 1);
    maxCol = Math.max(maxCol, table.range.end.col + 1);
  }
  const ruleRanges = [...source.conditionalFormats ?? [], ...source.dataValidations ?? []].flatMap(rule => rule.ranges);
  maxRow = Math.max(maxRow, finiteRuleExtent(ruleRanges, "row", MAX_ROWS));
  maxCol = Math.max(maxCol, finiteRuleExtent(ruleRanges, "col", MAX_COLS));
  for (const hyperlink of source.hyperlinks ?? []) {
    // Hyperlink records are independent; unlike CF/DV, adjacent records must
    // not pool coverage. An edge axis retains at least the record's start cell.
    maxRow = Math.max(maxRow, (hyperlink.range.end.row === MAX_ROWS - 1
      ? hyperlink.range.start.row : hyperlink.range.end.row) + 1);
    maxCol = Math.max(maxCol, (hyperlink.range.end.col === MAX_COLS - 1
      ? hyperlink.range.start.col : hyperlink.range.end.col) + 1);
  }
  for (const note of source.notes ?? []) {
    maxRow = Math.max(maxRow, note.row + 1);
    maxCol = Math.max(maxCol, note.col + 1);
  }
  for (const comment of source.threadedComments ?? []) {
    maxRow = Math.max(maxRow, comment.row + 1);
    maxCol = Math.max(maxCol, comment.col + 1);
  }
  for (const range of source.printSettings?.printArea ?? []) {
    if (!spansWholeAxis(range, "row")) maxRow = Math.max(maxRow, range.end.row + 1);
    if (!spansWholeAxis(range, "col")) maxCol = Math.max(maxCol, range.end.col + 1);
  }
  for (const row of source.printSettings?.manualRowBreaks ?? []) {
    maxRow = Math.max(maxRow, row + 1);
  }
  for (const col of source.printSettings?.manualColumnBreaks ?? []) {
    maxCol = Math.max(maxCol, col + 1);
  }
  if (source.printSettings?.repeatRows) {
    maxRow = Math.max(maxRow, source.printSettings.repeatRows.end + 1);
  }
  if (source.printSettings?.repeatColumns) {
    maxCol = Math.max(maxCol, source.printSettings.repeatColumns.end + 1);
  }
  for (const editableRange of source.protection?.editableRanges ?? []) {
    for (const range of editableRange.ranges) {
      maxRow = Math.max(maxRow, range.end.row + 1);
      maxCol = Math.max(maxCol, range.end.col + 1);
    }
  }
  if (source.frozenRows > 0) maxRow = Math.max(maxRow, source.frozenRows + 1);
  if (source.frozenColumns > 0) maxCol = Math.max(maxCol, source.frozenColumns + 1);
  if (source.visibility === "very-hidden") {
    warnings.add(
      "sheet-visibility",
      "Very-hidden worksheets are imported as ordinarily hidden worksheets.",
      source.name,
    );
  }
  const rowGroups = coreDimensionsToOutlineGroups(
    source.rows.map((dimension) => ({
      start: dimension.index,
      end: dimension.index,
      hidden: dimension.hidden,
      outlineLevel: dimension.outlineLevel,
      collapsed: dimension.collapsed,
    })),
    "row",
  );
  const columnGroups = coreDimensionsToOutlineGroups(
    source.columns.map((dimension) => ({
      start: dimension.min,
      end: dimension.max,
      hidden: dimension.hidden,
      outlineLevel: dimension.outlineLevel,
      collapsed: dimension.collapsed,
    })),
    "column",
  );
  const zoom = importWorksheetZoom(source, warnings);
  const worksheet: XlsxBridgeWorksheet = {
    id: sheetId,
    name: source.name,
    visibility: source.visibility === "visible" ? "visible" : "hidden",
    ...(tabColor ? { tabColor } : {}),
    showGridlines: source.showGridlines,
    showZeros: source.showZeros ?? true,
    ...(zoom === WORKSHEET_ZOOM_DEFAULT ? {} : {zoom}),
    gridRows: Math.max(DEFAULT_ROWS, maxRow),
    gridCols: Math.max(DEFAULT_COLS, maxCol),
    cells,
    borderEdges: {},
    merges,
    ...axes,
    columnWidths: {},
    rowHeights: {},
    hiddenColumns: {},
    hiddenRows: {},
    filteredRows: {},
    frozenRows: source.frozenRows,
    frozenColumns: source.frozenColumns,
    printSettings: xlsxPrintSettingsToWorkbook(source.printSettings),
    protection: xlsxProtectionToWorkbook(source.protection),
    ...(rowGroups.length > 0 ? { rowGroups } : {}),
    ...(columnGroups.length > 0 ? { columnGroups } : {}),
    ...(source.conditionalFormats?.length
      ? {
          conditionalFormats: coreConditionalFormatsToState(
            source.conditionalFormats,
            differentialStyles,
            warnings,
            source.name,
          ),
        }
      : {}),
  };
  if (source.defaultRowHeight !== undefined) {
    const height = Math.max(MIN_ROW_HEIGHT, excelRowHeightToPixels(source.defaultRowHeight));
    worksheet.defaultRowHeight = height;
    if (pixelsToExcelRowHeight(height) !== source.defaultRowHeight) {
      warnings.add("dimensions-approximated", "Excel column widths and row heights are converted approximately.", source.name);
    }
  }
  if (source.zeroHeight) {
    warnings.add("default-hidden-rows",
      "Rows hidden by default (sheetFormatPr zeroHeight) are not supported; default rows remain visible.", source.name);
  }
  for (const cell of source.cells) {
    if (++work % 1024 === 0) yield;
    const formula = cell.formula;
    if (formula?.kind !== "array" && formula?.kind !== "dynamic-array") continue;
    if (!formula.reference) {
      throw new XlsxWorkbookFormatError(
        "invalid-file",
        `An array formula in ${source.name} is missing its projected range.`,
      );
    }
    const range = parseCoreFormulaRange(formula.reference);
    if (range.start.row !== cell.row || range.start.col !== cell.col) {
      throw new XlsxWorkbookFormatError(
        "invalid-file",
        `An array formula in ${source.name} is not anchored at the start of its range.`,
      );
    }
    const anchorKey = cellKey(cell.row, cell.col);
    const anchor = worksheet.cells[anchorKey];
    if (!anchor) {
      throw new XlsxWorkbookFormatError(
        "invalid-file",
        `An array formula in ${source.name} has no anchor cell.`,
      );
    }
    anchor.spill = {
      kind: "anchor",
      width: range.end.col - range.start.col + 1,
      height: range.end.row - range.start.row + 1,
    };
    for (let row = range.start.row; row <= range.end.row; row++) {
      for (let col = range.start.col; col <= range.end.col; col++) {
        if (row === cell.row && col === cell.col) continue;
        const key = cellKey(row, col);
        const existing = worksheet.cells[key];
        worksheet.cells[key] = {
          input: "",
          value: existing?.value ?? null,
          ...(existing?.format ? { format: existing.format } : {}),
          spill: {
            kind: "child",
            anchor: { row: cell.row, col: cell.col },
          },
        };
      }
    }
    maxRow = Math.max(maxRow, range.end.row + 1);
    maxCol = Math.max(maxCol, range.end.col + 1);
    if (formula.kind === "array") {
      warnings.add(
        "formula-result",
        "Legacy Excel array formulas are imported into the dynamic spill model.",
        source.name,
      );
    }
  }
  for (const dimension of source.columns) {
    if (dimension.width === undefined && !dimension.hidden && !dimension.outlineLevel && !dimension.collapsed) continue;
    for (let col = dimension.min; col <= dimension.max; col++) {
      axisImportWork.dimensionVisits++;
      if (dimension.width !== undefined) {
        worksheet.columnWidths[col] = excelColumnWidthToPixels(dimension.width);
        warnings.add(
          "dimensions-approximated",
          "Excel column widths and row heights are converted approximately.",
          source.name,
        );
      }
      if (
        dimension.hidden
        && !columnGroups.some((group) => (
          group.collapsed && col >= group.start && col <= group.end
        ))
      ) worksheet.hiddenColumns![col] = true;
      maxCol = Math.max(maxCol, col + 1);
    }
  }
  for (const dimension of source.rows) {
    if (dimension.height !== undefined || dimension.hidden || dimension.outlineLevel || dimension.collapsed) axisImportWork.dimensionVisits++;
    if (dimension.height !== undefined) {
      worksheet.rowHeights[dimension.index] = excelRowHeightToPixels(dimension.height);
      warnings.add(
        "dimensions-approximated",
        "Excel column widths and row heights are converted approximately.",
        source.name,
      );
    }
    if (
      dimension.hidden
      && !rowGroups.some((group) => (
        group.collapsed
        && dimension.index >= group.start
        && dimension.index <= group.end
      ))
    ) worksheet.hiddenRows![dimension.index] = true;
    if (dimension.height !== undefined || dimension.hidden || dimension.outlineLevel || dimension.collapsed)
      maxRow = Math.max(maxRow, dimension.index + 1);
  }
  worksheet.gridRows = Math.max(DEFAULT_ROWS, maxRow);
  worksheet.gridCols = Math.max(DEFAULT_COLS, maxCol);
  if (source.autoFilter) {
    const isHiddenInFile = createHiddenInFilePredicate(source.rows);
    const mapping = coreAutoFilterToState(
      source.autoFilter,
      worksheet,
      differentialStyles,
      warnings,
      source.name,
      dateSystem,
      isHiddenInFile,
      undefined,
      colorTheme,
    );
    worksheet.filters = mapping.filter;
    worksheet.filterLoss = mapping.loss;
  }
  const activeFilterRanges = [
    ...(source.autoFilter && (source.autoFilter.columns.length || source.autoFilter.unsupportedColumns?.length) ? [source.autoFilter.range] : []),
    ...(source.tables ?? []).flatMap((table) => (
      table.autoFilter && (table.autoFilter.columns.length || table.autoFilter.unsupportedColumns?.length) ? [table.autoFilter.range] : []
    )),
  ];
  for (const key of Object.keys(worksheet.hiddenRows ?? {})) {
    const row = Number(key);
    if (activeFilterRanges.some((range) => row > range.start.row && row <= range.end.row)) {
      delete worksheet.hiddenRows![row];
      worksheet.filteredRows![row] = true;
    }
  }
  borderRecords.forEach(([cell, border], index) => importCellBorders(worksheet, cell, border, index));
  return worksheet;
}

interface CoreOutlineDimension {
  readonly start: number;
  readonly end: number;
  readonly hidden?: boolean;
  readonly outlineLevel?: number;
  readonly collapsed?: boolean;
}

function coreDimensionsToOutlineGroups(
  dimensions: readonly CoreOutlineDimension[],
  axis: "row" | "column",
): WorksheetOutlineGroup[] {
  const byIndex = new Map<number, {
    hidden: boolean;
    outlineLevel: number;
    collapsed: boolean;
  }>();
  let maximumLevel = 0;
  for (const dimension of dimensions) {
    if (!dimension.outlineLevel && !dimension.collapsed && !dimension.hidden) continue;
    for (let index = dimension.start; index <= dimension.end; index += 1) {
      axisImportWork.outlineVisits++;
      const outlineLevel = dimension.outlineLevel ?? 0;
      maximumLevel = Math.max(maximumLevel, outlineLevel);
      byIndex.set(index, {
        hidden: dimension.hidden === true,
        outlineLevel,
        collapsed: dimension.collapsed === true,
      });
    }
  }
  const indexes = [...byIndex.keys()].sort((left, right) => left - right);
  const groups: WorksheetOutlineGroup[] = [];
  const seenRanges = new Set<string>();
  for (let level = 1; level <= maximumLevel; level += 1) {
    let start: number | null = null;
    let end = -1;
    const finish = () => {
      if (start === null) return;
      const key = `${start}:${end}`;
      if (!seenRanges.has(key)) {
        const collapsed = byIndex.get(end + 1)?.collapsed === true
          || byIndex.get(start - 1)?.collapsed === true
          || byIndex.get(end)?.collapsed === true
          || Array.from({ length: end - start + 1 }, (_, offset) => start! + offset)
            .every((index) => byIndex.get(index)?.hidden === true);
        groups.push({
          id: `xlsx-outline-${axis}-${level}-${start + 1}-${end + 1}`,
          start,
          end,
          collapsed,
        });
        seenRanges.add(key);
      }
      start = null;
      end = -1;
    };
    for (const index of indexes) {
      const included = (byIndex.get(index)?.outlineLevel ?? 0) >= level;
      if (!included || (start !== null && index !== end + 1)) finish();
      if (included) {
        if (start === null) start = index;
        end = index;
      }
    }
    finish();
  }
  return groups.sort((left, right) => (
    left.start - right.start || right.end - left.end || left.id.localeCompare(right.id)
  ));
}

function parseCoreFormulaRange(reference: string): {
  start: { row: number; col: number };
  end: { row: number; col: number };
} {
  const [startText, endText = startText, extra] = reference.split(":");
  const start = startText ? labelToCoord(startText.replace(/\$/g, "")) : null;
  const end = endText ? labelToCoord(endText.replace(/\$/g, "")) : null;
  if (
    extra !== undefined
    || !start
    || !end
    || start.row < 0
    || start.col < 0
    || end.row < start.row
    || end.col < start.col
    || end.row >= MAX_XLSX_ROWS
    || end.col >= MAX_XLSX_COLUMNS
  ) {
    throw new XlsxWorkbookFormatError(
      "invalid-file",
      `The formula range is invalid: ${JSON.stringify(reference)}.`,
    );
  }
  return { start, end };
}

function parseDefinedNameRange(
  expression: string,
  sheets: Record<string, Worksheet>,
  fallbackSheetId?: string,
): { sheetId: string; start: { row: number; col: number }; end: { row: number; col: number } } | null {
  const separator = expression.lastIndexOf("!");
  let sheetId = fallbackSheetId;
  let rangeText = expression;
  if (separator >= 0) {
    const rawSheetName = expression.slice(0, separator).trim();
    const sheetName = rawSheetName.startsWith("'") && rawSheetName.endsWith("'")
      ? rawSheetName.slice(1, -1).replace(/''/g, "'")
      : rawSheetName;
    const normalizedSheetName = sheetName.normalize("NFC").toLowerCase();
    sheetId = Object.values(sheets).find(
      (sheet) => sheet.name.normalize("NFC").toLowerCase() === normalizedSheetName,
    )?.id;
    rangeText = expression.slice(separator + 1);
  }
  if (!sheetId) return null;
  const [startText, endText = startText, extra] = rangeText.split(":");
  if (extra !== undefined || !startText || !endText) return null;
  if (!/^\$[A-Z]+\$[1-9]\d*$/i.test(startText) || !/^\$[A-Z]+\$[1-9]\d*$/i.test(endText)) {
    return null;
  }
  const start = labelToCoord(startText.replace(/\$/g, ""));
  const end = labelToCoord(endText.replace(/\$/g, ""));
  if (
    !start
    || !end
    || start.row < 0
    || start.col < 0
    || end.row < start.row
    || end.col < start.col
    || end.row >= MAX_XLSX_ROWS
    || end.col >= MAX_XLSX_COLUMNS
  ) {
    throw new XlsxWorkbookFormatError(
      "invalid-file",
      `Defined-name range ${JSON.stringify(expression)} has invalid or reversed bounds.`,
    );
  }
  return { sheetId, start, end };
}

function coreDefinedNamesToState(
  definedNames: readonly XlsxCoreDefinedNameRecord[],
  sheets: Record<string, Worksheet>,
  sheetOrder: readonly string[],
  warnings: WarningBag,
): Record<string, NamedRange> {
  const namedRanges: Record<string, NamedRange> = {};
  const occupiedByScope = new Map<string, XlsxNameSet>();
  for (const definedName of definedNames) {
    if (definedName.name.toLowerCase().startsWith("_xl")) {
      warnings.add("named-ranges", "Reserved SpreadsheetML defined names are not imported as user names.");
      continue;
    }
    if (!isValidNamedRangeName(definedName.name)) {
      warnings.add("named-ranges", "An invalid workbook defined name was not imported.");
      continue;
    }
    const localSheetId = definedName.localSheetIndex === undefined
      ? undefined
      : sheetOrder[definedName.localSheetIndex];
    if (definedName.localSheetIndex !== undefined && !localSheetId) {
      throw new XlsxWorkbookFormatError(
        "invalid-file",
        `Defined name ${JSON.stringify(definedName.name)} targets a missing local worksheet.`,
      );
    }
    const scope = localSheetId
      ? { kind: "worksheet" as const, sheetId: localSheetId }
      : { kind: "workbook" as const };
    const scopeKey = localSheetId ?? "workbook";
    const occupied = occupiedByScope.get(scopeKey) ?? new XlsxNameSet();
    if (occupied.has(definedName.name)) {
      warnings.add("named-ranges", `Defined name ${JSON.stringify(definedName.name)} conflicts with another name at runtime or on export and was not imported.`);
      continue;
    }
    occupied.add(definedName.name);
    occupiedByScope.set(scopeKey, occupied);
    const comment = definedName.comment;
    if ((comment?.length ?? 0) > 255) {
      warnings.add("named-ranges", "An overlong defined-name comment was not imported.");
    }
    if (definedName.hidden) {
      warnings.add("named-ranges", "Hidden defined names are imported as visible names.");
    }
    const parsedRange = parseDefinedNameRange(definedName.expression, sheets, localSheetId);
    const key = getNamedRangeStorageKey(definedName.name, scope);
    if (parsedRange) {
      const cellCount = (parsedRange.end.row - parsedRange.start.row + 1)
        * (parsedRange.end.col - parsedRange.start.col + 1);
      if (cellCount > MAX_XLSX_NAMED_RANGE_CELLS) {
        throw new XlsxWorkbookFormatError(
          "file-too-large",
          "An XLSX named range exceeds the supported expansion limit.",
        );
      }
      namedRanges[key] = {
        name: definedName.name,
        sheetId: parsedRange.sheetId,
        start: parsedRange.start,
        end: parsedRange.end,
        scope,
        ...(comment && comment.length <= 255 ? { comment } : {}),
      };
      continue;
    }
    const baseSheetId = localSheetId ?? sheetOrder[0];
    if (!baseSheetId) continue;
    if (hasExternalDefinedNameReference(definedName.expression)) {
      warnings.add("external-links", "External references in defined names are preserved but remain unresolved.");
    }
    const baseCell = { row: 0, col: 0 };
    namedRanges[key] = {
      name: definedName.name,
      sheetId: baseSheetId,
      start: baseCell,
      end: baseCell,
      scope,
      refersTo: `=${normalizeSpreadsheetFormula(definedName.expression)}`,
      baseCell,
      ...(comment && comment.length <= 255 ? { comment } : {}),
    };
  }
  return namedRanges;
}

function* coreWorkbookToState(
  source: XlsxCoreWorkbookRecord,
  warnings: WarningBag,
  automaticFontStyleIndexes: readonly number[],
  styleFonts: readonly XlsxCoreFontRecord[] | undefined,
): Generator<void, XlsxBridgeDocument, unknown> {
  const automaticAxisFonts = new Set(source.defaultFontColor === undefined ? [] : automaticFontStyleIndexes);
  const sheets: Record<string, XlsxBridgeWorksheet> = {};
  const sheetOrder: string[] = [];
  let rows = DEFAULT_ROWS;
  let cols = DEFAULT_COLS;
  for (const [index, sheet] of source.sheets.entries()) {
    yield;
    const sheetId = `sheet-${index + 1}`;
    const mapped = yield* coreWorksheetToWorksheet(
      sheet,
      sheetId,
      warnings,
      source.styles,
      source.differentialStyles ?? [],
      source.dateSystem,
      automaticAxisFonts,
      source.colorTheme,
    );
    sheets[sheetId] = mapped;
    sheetOrder.push(sheetId);
    rows = Math.max(rows, mapped.gridRows ?? DEFAULT_ROWS);
    cols = Math.max(cols, mapped.gridCols ?? DEFAULT_COLS);
  }
  const namedRanges = coreDefinedNamesToState(
    source.definedNames ?? [],
    sheets,
    sheetOrder,
    warnings,
  );
  source.sheets.forEach((sourceSheet, index) => {
    const sheetId = sheetOrder[index];
    const sheet = sheetId ? sheets[sheetId] : undefined;
    if (!sheetId || !sheet) return;
    if (sourceSheet.dataValidations?.length) {
      const rules = coreDataValidationsToState(
        sourceSheet.dataValidations,
        sheetId,
        sheets,
        namedRanges,
        warnings,
        sourceSheet.name,
      );
      if (rules?.length) sheet.dataValidationRules = rules;
    }
    if (sourceSheet.hyperlinks?.length) {
      applyCoreHyperlinksToState(
        sourceSheet.hyperlinks,
        sheetId,
        sheets,
        namedRanges,
        warnings,
        sourceSheet.name,
      );
    }
    if (sourceSheet.notes?.length) {
      applyCoreNotesToState(sourceSheet.notes, sheet);
    }
    if (sourceSheet.threadedComments?.length) {
      applyCoreThreadedCommentsToState(
        sourceSheet.threadedComments,
        source.commentPersons ?? [],
        sheet,
      );
    }
  });
  const tables = coreTablesToState(source, sheetOrder, sheets, warnings, Object.values(namedRanges).map(name => name.name));
  const pivots = corePivotsToState(source, sheetOrder, sheets, tables, warnings);
  // Spill and supported pivot classification has removed generated text by now.
  // Only retained authored literals may contribute runs or their diagnostics.
  let richTextWork = 0;
  for (const [index, sourceSheet] of source.sheets.entries()) {
    const sheet = sheets[sheetOrder[index]];
    for (const cell of sourceSheet.cells) {
      if (++richTextWork % 1024 === 0) yield;
      const key = cellKey(cell.row, cell.col), data = sheet.cells[key];
      if (!data || data.spill || cell.formula !== undefined || cell.value?.kind !== "string" || !cell.value.runs || typeof data.value !== "string") continue;
      const styleIndex = cell.styleIndex ?? 0;
      const style = source.styles[styleIndex] ?? {};
      const richText = importCellTextRuns(cell.value.runs, data.value, coreStyleToCellFormat(style), source.defaultFont, warnings, sourceSheet.name, styleFonts?.[styleIndex] ?? style.font);
      if (richText) sheet.cells[key] = {...data, richText};
    }
  }
  const sheetObjects = {
    ...coreChartsToState(
      source,
      sheetOrder,
      pivots.pivotTables,
      warnings,
    ),
    ...coreImagesToState(source, sheetOrder),
  };
  return {
    sheets,
    sheetOrder,
    config: { rows, cols },
    namedRanges,
    tables,
    pivotSources: pivots.pivotSources,
    pivotTables: pivots.pivotTables,
    sheetObjects,
    customColors: [...(source.customColors ?? [])],
    ...(source.colorTheme ? {colorTheme: source.colorTheme} : {}),
    ...(source.defaultFontColor !== undefined ? {defaultTextColor: source.defaultFontColor} : {}),
  };
}

function absoluteRangeReference(namedRange: NamedRange): string {
  const start = `$${colToLetter(namedRange.start.col)}$${namedRange.start.row + 1}`;
  const end = `$${colToLetter(namedRange.end.col)}$${namedRange.end.row + 1}`;
  return start === end ? start : `${start}:${end}`;
}

function stateDefinedNamesToCore(
  state: XlsxBridgeDocument,
  warnings: WarningBag,
): XlsxCoreDefinedNameRecord[] {
  const sheetIndexById = new Map(state.sheetOrder.map((sheetId, index) => [sheetId, index]));
  const result: XlsxCoreDefinedNameRecord[] = [];
  for (const [, namedRange] of Object.entries(state.namedRanges ?? {})
    .sort(([left], [right]) => left.localeCompare(right))) {
    const scope = getNamedRangeScope(namedRange);
    const localSheetIndex = scope.kind === "worksheet"
      ? sheetIndexById.get(scope.sheetId)
      : undefined;
    if (
      !isValidNamedRangeName(namedRange.name)
      || namedRange.name.toLowerCase().startsWith("_xl")
      || namedRange.source
      || (scope.kind === "worksheet" && localSheetIndex === undefined)
      || (namedRange.comment?.length ?? 0) > 255
    ) {
      warnings.add(
        "named-ranges",
        "Invalid, generated, orphaned, and overlong-comment defined names are not exported.",
      );
      continue;
    }
    let expression: string;
    if (namedRange.refersTo !== undefined) {
      const formula = namedRange.refersTo.trim();
      expression = serializeSpreadsheetFormula(formula.startsWith("=") ? formula.slice(1) : formula);
      if (!expression) {
        warnings.add("named-ranges", "An empty defined-name formula was not exported.");
        continue;
      }
      if ((namedRange.baseCell?.row ?? 0) !== 0 || (namedRange.baseCell?.col ?? 0) !== 0) {
        warnings.add(
          "named-ranges",
          "A relative defined-name formula is exported using SpreadsheetML's A1 base context.",
        );
      }
      if (hasExternalDefinedNameReference(expression)) {
        warnings.add("external-links", "External references in defined names are exported without linked workbook parts.");
      }
    } else if (namedRange.referenceError) {
      expression = "#REF!";
    } else {
      const sheet = state.sheets[namedRange.sheetId];
      if (!sheet) {
        warnings.add("named-ranges", "A named range targeting a missing worksheet was not exported.");
        continue;
      }
      if (
        !Number.isInteger(namedRange.start.row)
        || !Number.isInteger(namedRange.start.col)
        || !Number.isInteger(namedRange.end.row)
        || !Number.isInteger(namedRange.end.col)
        || namedRange.start.row < 0
        || namedRange.start.col < 0
        || namedRange.end.row < namedRange.start.row
        || namedRange.end.col < namedRange.start.col
        || namedRange.end.row >= MAX_XLSX_ROWS
        || namedRange.end.col >= MAX_XLSX_COLUMNS
      ) {
        throw new XlsxWorkbookFormatError(
          "invalid-file",
          `Named range ${JSON.stringify(namedRange.name)} has invalid bounds.`,
        );
      }
      const cellCount = (namedRange.end.row - namedRange.start.row + 1)
        * (namedRange.end.col - namedRange.start.col + 1);
      if (cellCount > MAX_XLSX_NAMED_RANGE_CELLS) {
        warnings.add("named-ranges", "A very large named range was not exported.");
        continue;
      }
      expression = `${quoteExcelSheetName(sheet.name)}!${absoluteRangeReference(namedRange)}`;
    }
    result.push({
      name: namedRange.name,
      expression,
      ...(localSheetIndex !== undefined ? { localSheetIndex } : {}),
      ...(namedRange.comment ? { comment: namedRange.comment } : {}),
    });
  }
  return result;
}

function stateHyperlinksToCore(
  sheet: Worksheet,
  state: XlsxBridgeDocument,
  warnings: WarningBag,
): XlsxCoreHyperlinkRecord[] {
  const result: XlsxCoreHyperlinkRecord[] = [];
  for (const [key, cell] of Object.entries(sheet.cells).sort(([left], [right]) => (
    left.localeCompare(right)
  ))) {
    const hyperlink = cell.hyperlink;
    if (!hyperlink) continue;
    const coord = parseKey(key);
    if (
      !Number.isInteger(coord.row)
      || !Number.isInteger(coord.col)
      || coord.row < 0
      || coord.col < 0
      || coord.row >= MAX_XLSX_ROWS
      || coord.col >= MAX_XLSX_COLUMNS
    ) {
      throw new XlsxWorkbookFormatError(
        "invalid-file",
        "A hyperlink is attached to an invalid cell coordinate.",
      );
    }
    const metadata = {
      ...(hyperlink.tooltip !== undefined ? { tooltip: hyperlink.tooltip } : {}),
      ...(hyperlink.display !== undefined ? { display: hyperlink.display } : {}),
    };
    let target: Pick<XlsxCoreHyperlinkRecord, "externalTarget" | "location">;
    if (hyperlink.kind === "external") {
      if (!hyperlink.target || /[\u0000-\u001F\u007F]/.test(hyperlink.target)) {
        throw new XlsxWorkbookFormatError(
          "invalid-file",
          "An external hyperlink has an invalid target.",
        );
      }
      target = {
        externalTarget: hyperlink.target,
        ...(hyperlink.location !== undefined
          ? { location: hyperlink.location.replace(/^#/, "") }
          : {}),
      };
    } else if (hyperlink.kind === "range") {
      const targetSheet = state.sheets[hyperlink.sheetId];
      if (!targetSheet) {
        warnings.add(
          "hyperlinks",
          "A hyperlink targeting a missing worksheet was not exported.",
          sheet.name,
        );
        continue;
      }
      target = {
        location: `${quoteExcelSheetName(targetSheet.name)}!${absoluteSelectionRangeReference(hyperlink.range)}`,
      };
    } else {
      if (!isValidNamedRangeName(hyperlink.name)) {
        warnings.add(
          "hyperlinks",
          "A hyperlink with an invalid named-range target was not exported.",
          sheet.name,
        );
        continue;
      }
      if (hyperlink.scope) {
        const name = resolveNamedRange(state.namedRanges ?? {}, hyperlink.name, sheet.id, hyperlink.scope);
        const destination = name && state.sheets[name.sheetId];
        if (!name || !destination || name.referenceError || name.refersTo) {
          warnings.add("hyperlinks", "An unresolved scoped named hyperlink was not exported.", sheet.name);
          continue;
        }
        target = {location: `${quoteExcelSheetName(destination.name)}!${absoluteSelectionRangeReference(name)}`};
        warnings.add("hyperlinks", "A scoped named hyperlink was exported as its current cell range; its defined-name binding was not preserved.", sheet.name);
      } else target = { location: hyperlink.name };
    }
    result.push({
      range: { start: { ...coord }, end: { ...coord } },
      ...target,
      ...metadata,
    });
  }
  return result;
}

interface CoreOutlineExportDimension {
  outlineLevel?: number;
  hidden?: boolean;
  collapsed?: boolean;
}

function stateOutlineDimensionsToCore(
  groups: readonly WorksheetOutlineGroup[],
  axisLimit: number,
  warnings: WarningBag,
  sheetName: string,
): Map<number, CoreOutlineExportDimension> {
  const dimensions = new Map<number, CoreOutlineExportDimension>();
  let depthApproximated = false;
  for (const group of groups) {
    for (let index = group.start; index <= group.end; index += 1) {
      const dimension = dimensions.get(index) ?? {};
      const nextLevel = (dimension.outlineLevel ?? 0) + 1;
      if (nextLevel > 7) depthApproximated = true;
      dimension.outlineLevel = Math.min(7, nextLevel);
      if (group.collapsed) dimension.hidden = true;
      dimensions.set(index, dimension);
    }
    if (group.collapsed) {
      const summaryIndex = group.end + 1 < axisLimit
        ? group.end + 1
        : group.start > 0 ? group.start - 1 : group.end;
      const summary = dimensions.get(summaryIndex) ?? {};
      summary.collapsed = true;
      dimensions.set(summaryIndex, summary);
    }
  }
  if (depthApproximated) {
    warnings.add(
      "dimensions-approximated",
      "Worksheet outline depth beyond Excel's seven levels was flattened at level seven.",
      sheetName,
    );
  }
  return dimensions;
}

const CLASSIC_EXCEL_ERRORS = new Set(["#NULL!", "#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!", "#N/A"]);

function stateWorksheetToCore(
  sheetId: string,
  sheet: Worksheet,
  tables: readonly XlsxCoreTableRecord[],
  state: XlsxBridgeDocument,
  warnings: WarningBag,
  styleRegistry: CoreStyleRegistry,
  differentialStyleRegistry: CoreDifferentialStyleRegistry,
  commentPersonRegistry: CoreCommentPersonRegistry,
  pivotTables: readonly XlsxCorePivotTableRecord[],
  pivotCells: readonly CorePivotMaterializedCell[],
  pivotExportsById: ReadonlyMap<string, PreparedPivotExport>,
  retainedPivotCells = false,
): XlsxCoreWorksheetRecord {
  const tabColor = normalizeDocumentColor(sheet.tabColor);
  const cells: XlsxCoreCellRecord[] = [];
  const cellKeys = new Set(Object.keys(sheet.cells));
  for (const key of Object.keys(sheet.borderEdges)) {
    const ref = parseBorderEdgeKey(key);
    if (!ref) continue;
    for (const owner of ["start", "end"] as const) {
      const coord = getOwnerCellForBorderEdge(ref, owner);
      if (coord && coord.row >= 0 && coord.col >= 0) cellKeys.add(cellKey(coord.row, coord.col));
    }
  }
  for (const key of cellKeys) {
    const coord = parseKey(key);
    if (!Number.isInteger(coord.row) || !Number.isInteger(coord.col)) {
      throw new XlsxWorkbookFormatError("invalid-file", "A workbook contains an invalid cell key.");
    }
    const cell = sheet.cells[key];
    const border = exportCellBorder(sheet, coord.row, coord.col);
    // An edge also contributes a candidate coordinate on its unowned side.
    // Axis coverage alone must not turn that neighbour into a cell record.
    if (!cell && !border) continue;
    const format = resolveAuthoredCellFormat(cell?.format, sheet.rowFormats, sheet.columnFormats, coord.row, coord.col);
    const styledCell = format ? {...(cell ?? {input: "", value: null}),
      format: cell?.format ? format : materializeInheritedFontColor(format, state.defaultTextColor)} : cell;
    const style = cellToCoreStyle(styledCell, border, warnings, sheet.name);
    const styleIndex = styleRegistry.add(style);
    const record = cell
      ? stateCellToCore(cell, coord.row, coord.col, styleIndex, style.font, state.defaultTextColor)
      : styleIndex > 0 ? { row: coord.row, col: coord.col, styleIndex } : null;
    if (record) cells.push(record);
  }
  const coreCellByKey = new Map(cells.map((cell) => [cellKey(cell.row, cell.col), cell]));
  const seenPivotCells = new Set<string>();
  for (const pivotCell of pivotCells) {
    const key = cellKey(pivotCell.row, pivotCell.col);
    if (seenPivotCells.has(key)) {
      throw new XlsxWorkbookFormatError(
        "invalid-file",
        "PivotTable materialized output ranges overlap.",
      );
    }
    seenPivotCells.add(key);
    const value = pivotCoreValue(pivotCell.value);
    const styleIndex = pivotCell.displayFormat
      ? styleRegistry.add(exportNumberFormat(pivotCell.displayFormat))
      : 0;
    const existing = coreCellByKey.get(key);
    if (existing) {
      if (sheet.cells[key] && retainedPivotCells) continue;
      if (sheet.cells[key]) {
        throw new XlsxWorkbookFormatError(
          "invalid-file",
          `PivotTable materialized output overlaps cell ${cellReferenceForMessage(pivotCell.row, pivotCell.col)}.`,
        );
      }
      const {numberFormatId: _numberFormatId, ...existingStyle} = existing.styleIndex !== undefined
        ? styleRegistry.styles[existing.styleIndex]
        : {};
      const combinedStyleIndex = pivotCell.displayFormat
        ? styleRegistry.add({
            ...existingStyle,
            ...exportNumberFormat(pivotCell.displayFormat),
          })
        : existing.styleIndex;
      const replacement: XlsxCoreCellRecord = {
        row: existing.row,
        col: existing.col,
        ...(value ? { value } : {}),
        ...(combinedStyleIndex !== undefined && combinedStyleIndex > 0
          ? { styleIndex: combinedStyleIndex }
          : {}),
      };
      cells[cells.indexOf(existing)] = replacement;
      coreCellByKey.set(key, replacement);
      continue;
    }
    if (!value && styleIndex === 0) continue;
    const record: XlsxCoreCellRecord = {
      row: pivotCell.row,
      col: pivotCell.col,
      ...(value ? { value } : {}),
      ...(styleIndex > 0 ? { styleIndex } : {}),
    };
    cells.push(record);
    coreCellByKey.set(key, record);
  }
  cells.sort((left, right) => left.row - right.row || left.col - right.col);
  // Apply compatibility policy after all worksheet cells (including materialized
  // results) have been collected. Formula errors will be recalculated by Excel.
  let literalErrors = 0;
  let example = "";
  for (const [index, record] of cells.entries()) {
    if (record.value?.kind !== "error" || CLASSIC_EXCEL_ERRORS.has(record.value.value)) continue;
    const {value, ...cell} = record;
    if (record.formula) cells[index] = cell;
    else {
      cells[index] = {...cell, value: {kind: "string", value: value.value}, stringStorage: "inline"};
      if (literalErrors++ === 0) example = `${colToLetter(record.col)}${record.row + 1}`;
    }
  }
  if (literalErrors) warnings.add("unsupported-content",
    `${literalErrors} cell(s) with error values Excel does not recognize were exported as text (for example ${example}).`, sheet.name);

  const columnOutline = stateOutlineDimensionsToCore(
    sheet.columnGroups ?? [],
    MAX_XLSX_COLUMNS,
    warnings,
    sheet.name,
  );
  const columnIndexes = new Set([
    ...Object.keys(sheet.columnWidths),
    ...Object.keys(sheet.hiddenColumns ?? {}),
    ...columnOutline.keys(),
  ].map(Number));
  const axisLosses = new Map<string, number>();
  const columns = exportColumnFormats(sheet, [...columnIndexes]
    .filter((col) => Number.isInteger(col) && col >= 0)
    .sort((left, right) => left - right)
    .map((col) => {
      const outline = columnOutline.get(col);
      return {
        min: col,
        max: col,
        ...(sheet.columnWidths[col] !== undefined
          ? { width: pixelsToExcelColumnWidth(sheet.columnWidths[col]!) }
          : {}),
        ...(sheet.hiddenColumns?.[col] || outline?.hidden ? { hidden: true } : {}),
        ...(outline?.outlineLevel ? { outlineLevel: outline.outlineLevel } : {}),
        ...(outline?.collapsed ? { collapsed: true } : {}),
      };
    }),
  styleRegistry, axisLosses, state.defaultTextColor);
  const rowOutline = stateOutlineDimensionsToCore(
    sheet.rowGroups ?? [],
    MAX_XLSX_ROWS,
    warnings,
    sheet.name,
  );
  if (Object.entries(sheet.hiddenRows ?? {}).some(([index, hidden]) => hidden && rowOutline.get(Number(index))?.hidden)
    || Object.entries(sheet.hiddenColumns ?? {}).some(([index, hidden]) => hidden && columnOutline.get(Number(index))?.hidden)) {
    warnings.add(
      "dimensions-approximated",
      "Manual row or column hiding inside collapsed outline groups is exported as collapsed visibility; the separate manual hiding state is not preserved.",
      sheet.name,
    );
  }
  const rowIndexes = new Set([
    ...Object.keys(sheet.rowHeights),
    ...Object.keys(sheet.hiddenRows ?? {}),
    ...Object.keys(sheet.filteredRows ?? {}),
    ...rowOutline.keys(),
  ].map(Number));
  const rowStyles = new Map<number, number>();
  for (const run of sheet.rowFormats ?? []) {
    // SpreadsheetML has one <row> per styled row, without a range attribute.
    const styleIndex = axisStyleIndex(run, styleRegistry, axisLosses, run.end - run.start + 1, state.defaultTextColor);
    for (let row = run.start; row <= run.end; row++) {rowIndexes.add(row); rowStyles.set(row, styleIndex);}
  }
  const rows = [...rowIndexes]
    .filter((row) => Number.isInteger(row) && row >= 0)
    .sort((left, right) => left - right)
    .map((row) => {
      const outline = rowOutline.get(row);
      return {
        index: row,
        ...(rowStyles.has(row) ? {styleIndex: rowStyles.get(row)!} : {}),
        ...(sheet.rowHeights[row] !== undefined
          ? { height: pixelsToExcelRowHeight(sheet.rowHeights[row]!) }
          : {}),
        ...(sheet.hiddenRows?.[row] || sheet.filteredRows?.[row] || outline?.hidden
          ? { hidden: true }
          : {}),
        ...(outline?.outlineLevel ? { outlineLevel: outline.outlineLevel } : {}),
        ...(outline?.collapsed ? { collapsed: true } : {}),
      };
    });
  publishAxisExportLosses(axisLosses, warnings, sheet.name);
  if (Object.keys(sheet.columnWidths).length > 0 || Object.keys(sheet.rowHeights).length > 0) {
    warnings.add(
      "dimensions-approximated",
      "Excel column widths and row heights are converted approximately.",
      sheet.name,
    );
  }
  const autoFilter = sheet.filters
    ? stateAutoFilterToCore(
        sheet.filters,
        sheet.filters.range,
        differentialStyleRegistry,
        warnings,
        sheet.name,
      )
    : undefined;
  const conditionalFormats = stateConditionalFormatsToCore(
    sheet,
    warnings,
    differentialStyleRegistry,
  );
  const dataValidations = stateDataValidationsToCore(sheet, state, warnings);
  const hyperlinks = stateHyperlinksToCore(sheet, state, warnings);
  const notes = stateNotesToCore(sheet);
  const threadedComments = stateThreadedCommentsToCore(sheet, commentPersonRegistry);
  const charts = stateChartsToCore(sheetId, state, warnings, pivotExportsById);
  const images = stateImagesToCore(sheetId, state);
  return {
    name: sheet.name,
    visibility: sheet.visibility === "hidden" ? "hidden" : "visible",
    ...(tabColor ? { tabColor } : {}),
    showGridlines: sheet.showGridlines !== false,
    showZeros: sheet.showZeros !== false,
    ...(sheet.zoom === undefined || sheet.zoom === WORKSHEET_ZOOM_DEFAULT ? {} : {
      zoomScale: String(sheet.zoom), zoomScaleNormal: String(sheet.zoom),
    }),
    ...(sheet.defaultRowHeight !== undefined
      ? {defaultRowHeight: pixelsToExcelRowHeight(sheet.defaultRowHeight), customHeight: true}
      : {}),
    frozenRows: sheet.frozenRows ?? 0,
    frozenColumns: sheet.frozenColumns ?? 0,
    columns,
    rows,
    cells,
    merges: Object.values(sheet.merges),
    ...(autoFilter ? { autoFilter } : {}),
    ...(tables.length > 0 ? { tables } : {}),
    ...(conditionalFormats.length > 0 ? { conditionalFormats } : {}),
    ...(dataValidations.length > 0 ? { dataValidations } : {}),
    ...(hyperlinks.length > 0 ? { hyperlinks } : {}),
    ...(notes.length > 0 ? { notes } : {}),
    ...(threadedComments.length > 0 ? { threadedComments } : {}),
    ...(charts.length > 0 ? { charts } : {}),
    ...(images.length > 0 ? { images } : {}),
    ...(pivotTables.length > 0 ? { pivotTables } : {}),
    printSettings: normalizeWorksheetPrintSettings(sheet.printSettings),
    protection: normalizeWorksheetProtection(sheet.protection),
  };
}

function stateToCoreWorkbook(
  state: XlsxBridgeDocument,
  warnings: WarningBag,
  pivotCaptures?: ReadonlyMap<string, XlsxPivotExportCapture>,
): XlsxCoreWorkbookRecord {
  if (state.sheetOrder.length === 0) {
    throw new XlsxWorkbookFormatError(
      "empty-workbook",
      "A workbook must contain at least one worksheet before XLSX export.",
    );
  }
  addUnsupportedExportWarnings(state, warnings);
  const exportedSheetIds = new Set(state.sheetOrder);
  const orphanedTable = Object.values(state.tables ?? {}).find((table) => (
    !exportedSheetIds.has(table.sheetId)
  ));
  if (orphanedTable) {
    throw new XlsxWorkbookFormatError(
      "invalid-file",
      `Table ${JSON.stringify(orphanedTable.name)} targets a missing worksheet.`,
    );
  }
  const styleRegistry = new CoreStyleRegistry();
  const differentialStyleRegistry = new CoreDifferentialStyleRegistry();
  const commentPersonRegistry = new CoreCommentPersonRegistry();
  const definedNames = stateDefinedNamesToCore(state, warnings);
  const customColors = normalizeDocumentCustomColors(state.customColors);
  const pivots = statePivotsToCore(state, warnings, pivotCaptures);
  let nextTableId = 1;
  const sheets = state.sheetOrder.map((sheetId) => {
    const sheet = state.sheets[sheetId];
    if (!sheet) {
      throw new XlsxWorkbookFormatError(
        "invalid-file",
        `Workbook sheet ${JSON.stringify(sheetId)} is missing.`,
      );
    }
    const tables = Object.entries(state.tables ?? {})
      .filter(([, table]) => table.sheetId === sheetId)
      .sort(([leftKey, left], [rightKey, right]) => (
        left.range.start.row - right.range.start.row
        || left.range.start.col - right.range.start.col
        || leftKey.localeCompare(rightKey)
      ))
      .map(([, table]) => stateTableToCore(
        table,
        nextTableId++,
        warnings,
        sheet.name,
        differentialStyleRegistry,
      ));
    return stateWorksheetToCore(
      sheetId,
      sheet,
      tables,
      state,
      warnings,
      styleRegistry,
      differentialStyleRegistry,
      commentPersonRegistry,
      pivots.pivotTablesBySheet.get(sheetId) ?? [],
      pivots.materializedCellsBySheet.get(sheetId) ?? [],
      pivots.preparedById,
      pivotCaptures !== undefined,
    );
  });
  const customTableStyles = Object.keys(state.tables ?? {}).length ? [fixedTableStyle(differentialStyleRegistry)] : [];
  const usedPivotStyles = new Set<XlsxCorePivotTableRecord["style"]["styleId"]>();
  for (const sheet of sheets) for (const pivot of sheet.pivotTables ?? []) {
    usedPivotStyles.add(pivot.style.styleId);
  }
  for (const id of usedPivotStyles) customTableStyles.push(fixedPivotStyle(id, differentialStyleRegistry));
  return {
    dateSystem: "1900",
    calculationMode: "automatic",
    fullCalculationOnLoad: true,
    ...(customColors.length > 0 ? { customColors } : {}),
    ...(commentPersonRegistry.values().length > 0
      ? { commentPersons: commentPersonRegistry.values() }
      : {}),
    styles: styleRegistry.styles,
    colorTheme: state.colorTheme,
    defaultFontColor: state.defaultTextColor,
    ...(customTableStyles.length ? {customTableStyles} : {}),
    ...(differentialStyleRegistry.styles.length > 0
      ? { differentialStyles: differentialStyleRegistry.styles }
      : {}),
    sheets,
    ...(definedNames.length > 0 ? { definedNames } : {}),
    ...(pivots.pivotCaches.length > 0 ? { pivotCaches: pivots.pivotCaches } : {}),
  };
}

export async function parseXlsxWorkbook(
  input: ArrayBuffer | Uint8Array,
): Promise<ParsedXlsxWorkbook> {
  return mapDecodedXlsxWorkbook(await readXlsx(input));
}

/** Shared bridge mapping for callers that also consume format-level caches. */
export function* planMapDecodedXlsxWorkbook(decoded: Awaited<ReturnType<typeof readXlsx>>): Generator<void, ParsedXlsxWorkbook, unknown> {
  const warnings = new WarningBag();
  warnings.addAll(decoded.warnings);
  const document = yield* coreWorkbookToState(decoded.workbook, warnings, decoded.automaticFontStyleIndexes ?? [], decoded.styleFonts);
  applyImportedAutomaticFontColors(decoded, document, warnings);
  // Resolve format references against their original names first; IDs then keep
  // those bindings stable while the runtime receives acceptable sheet names.
  const sheetNameKey = (name: string) => name.toUpperCase();
  const occupiedNames = new XlsxNameSet(Object.values(document.sheets).map(sheet => sheet.name), sheetNameKey);
  const retainedNames = new XlsxNameSet([], sheetNameKey);
  for (const sheet of Object.values(document.sheets)) {
    if (sheet.name.trim() && sheet.name.length <= 31 && !/[\\/?:*\[\]\x00-\x1f]/.test(sheet.name)
      && !sheet.name.startsWith("'") && !sheet.name.endsWith("'") && !retainedNames.has(sheet.name)) {
      retainedNames.add(sheet.name);
      continue;
    }
    const original = sheet.name;
    const stem = (original.trim() ? original : "Sheet").replace(/[\\/?:*\[\]\x00-\x1f]/g, "_").replace(/^'|'$/g, "_").slice(0, 31) || "Sheet";
    let renamed = stem, suffix = 1;
    while (occupiedNames.has(renamed)) {
      const ending = `_${suffix++}`;
      renamed = stem.slice(0, 31 - ending.length) + ending;
    }
    occupiedNames.add(renamed);
    retainedNames.add(renamed);
    sheet.name = renamed;
    yield* planMapRuntimeXlsxFormulas(document, formula => renameXlsxSheetReferences(formula, original, renamed));
    warnings.add("unsupported-content", `Worksheet ${JSON.stringify(original)} was renamed to ${JSON.stringify(renamed)} because its decoded name is not accepted by the runtime.`, renamed);
  }
  return {
    document,
    state: document,
    warnings: warnings.values(),
  };
}

export async function serializeXlsxWorkbook(
  state: XlsxBridgeDocument,
  pivotCaptures?: ReadonlyMap<string, XlsxPivotExportCapture>,
): Promise<SerializedXlsxWorkbook> {
  const warnings = new WarningBag();
  const workbook = stateToCoreWorkbook(state, warnings, pivotCaptures);
  return {
    bytes: await writeXlsx(workbook, warning => warnings.addAll([warning])),
    warnings: warnings.values(),
  };
}

export function mapDecodedXlsxWorkbook(decoded: Awaited<ReturnType<typeof readXlsx>>): ParsedXlsxWorkbook {
  const plan = planMapDecodedXlsxWorkbook(decoded);
  let step = plan.next(); while (!step.done) step = plan.next();
  return step.value;
}

/** The document stores Normal zoom even when Excel saved another view mode. In Normal view Excel reads only
 * zoomScale (a lone zoomScaleNormal opens at 100%); "0" means the default, as Excel writes it. */
function importWorksheetZoom(source: XlsxCoreWorksheetRecord, warnings: WarningBag): number {
  const raw = source.view === undefined || source.view === "normal" ? source.zoomScale : source.zoomScaleNormal;
  if (raw === undefined || raw.trim() === "0") return WORKSHEET_ZOOM_DEFAULT;
  const value = /^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?$/.test(raw.trim()) ? Number(raw) : NaN;
  const zoom = Number.isFinite(value) && value > 0 ? normalizeWorksheetZoom(value) : WORKSHEET_ZOOM_DEFAULT;
  if (zoom !== value) warnings.add("unsupported-content",
    `Worksheet zoom ${JSON.stringify(raw)} was approximated as ${zoom}%.`, source.name);
  return zoom;
}
