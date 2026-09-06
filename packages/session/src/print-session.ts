import type { ChartPointRenderData } from "@msheet/charts";
import { legacyChartPointData } from "./legacy-chart-point-data";
import {
  normalizeBounds,
  unionBounds,
  type RectBounds,
} from "@msheet/core/bounds";
import { cloneBorderEdges } from "@msheet/core/borders";
import { colToLetter, parseKey } from "@msheet/core/cell-address";
import { getWorksheetOutlineHiddenMap } from "@msheet/core/worksheet-outline";
import type {
  BorderEdge,
  CellData,
  CellFormat,
  MergeRegion,
  SelectionRange,
  SelectionState,
  SheetObject,
  SpreadsheetTable,
  WorksheetHeaderFooter,
  WorksheetHeaderFooterField,
  WorksheetHeaderFooterSections,
  WorksheetPrintSettings,
  WorksheetPrintTitleRange,
} from "@msheet/core/types";
import type { SpreadsheetEngine, WorkbookReadView } from "@msheet/workbook";
import {
  createCellDisplayResolver,
  getCellDisplayTextAlign,
} from "./cell-display";
import { formatCellRange } from "./conditional-format-ranges";
import type { CellReadContext } from "./grid-read-session";
import {
  createPivotTableCellStyleReadModel,
  type SpreadsheetPivotTableCellStyleReadModel,
} from "./pivot-table-grid-read-model";

export type SpreadsheetPrintScope = "selection" | "active-sheet" | "workbook";

export interface SpreadsheetPrintScopeOptionReadModel {
  id: SpreadsheetPrintScope;
  enabled: boolean;
}

export interface SpreadsheetPrintCellReadModel {
  row: number;
  col: number;
  text: string;
  textAlign: "left" | "center" | "right";
  hyperlink?: boolean;
  format?: CellFormat;
  pivotTableStyle?: SpreadsheetPivotTableCellStyleReadModel;
}

export interface SpreadsheetPrintMergeReadModel {
  start: { row: number; col: number };
  end: { row: number; col: number };
}

export interface SpreadsheetPrintSheetObjectReadModel {
  object: SheetObject;
  chartData?: ChartPointRenderData | null;
}

export interface SpreadsheetPrintSheetReadModel {
  sheetId: string;
  sheetName: string;
  settings: WorksheetPrintSettings;
  regions: RectBounds[];
  columnWidths: Record<number, number>;
  rowHeights: Record<number, number>;
  hiddenColumns: Record<number, boolean>;
  hiddenRows: Record<number, boolean>;
  filteredRows: Record<number, boolean>;
  rowLimit: number;
  columnLimit: number;
  borderEdges: Record<string, BorderEdge>;
  merges: Record<string, SpreadsheetPrintMergeReadModel>;
  tables: SpreadsheetTable[];
  sheetObjects: SpreadsheetPrintSheetObjectReadModel[];
  cells: SpreadsheetPrintCellReadModel[];
}

export type SpreadsheetPageLayoutReadModel = Pick<
  SpreadsheetPrintSheetReadModel,
  | "sheetId"
  | "settings"
  | "regions"
  | "columnWidths"
  | "rowHeights"
  | "hiddenColumns"
  | "hiddenRows"
  | "filteredRows"
  | "rowLimit"
  | "columnLimit"
>;

export interface SpreadsheetPrintReadModel {
  locale: string;
  scope: SpreadsheetPrintScope;
  scopeOptions: SpreadsheetPrintScopeOptionReadModel[];
  activeSheetPrintArea: SpreadsheetPrintAreaReadModel;
  activeSheetPageBreaks: SpreadsheetPrintPageBreakReadModel;
  activeSheetRepeatTitles: SpreadsheetPrintRepeatTitlesReadModel;
  activeSheetHeaderFooter: SpreadsheetPrintHeaderFooterReadModel;
  sheets: SpreadsheetPrintSheetReadModel[];
}

export interface SpreadsheetPrintAreaReadModel {
  ranges: SelectionRange[];
  rangeText: string;
  setFromSelection: {
    enabled: boolean;
    command: { kind: "setPrintAreaFromSelection" };
  };
  clear: {
    enabled: boolean;
    command: { kind: "clearPrintArea" };
  };
}

export type SpreadsheetPrintPageBreakAxis = "row" | "column";

export interface SpreadsheetPrintPageBreakItemReadModel {
  axis: SpreadsheetPrintPageBreakAxis;
  index: number;
  label: string;
  removeCommand: {
    kind: "removeManualPageBreak";
    axis: SpreadsheetPrintPageBreakAxis;
    index: number;
  };
}

export interface SpreadsheetPrintPageBreakReadModel {
  rowLimit: number;
  columnLimit: number;
  rowBreaks: SpreadsheetPrintPageBreakItemReadModel[];
  columnBreaks: SpreadsheetPrintPageBreakItemReadModel[];
  insertRowAtActiveCell: {
    enabled: boolean;
    command: { kind: "addManualPageBreak"; axis: "row"; index: number };
  };
  insertColumnAtActiveCell: {
    enabled: boolean;
    command: { kind: "addManualPageBreak"; axis: "column"; index: number };
  };
  clearAll: {
    enabled: boolean;
    command: { kind: "clearManualPageBreaks" };
  };
}

export interface SpreadsheetPrintRepeatTitleAxisReadModel {
  range?: WorksheetPrintTitleRange;
  rangeText: string;
  setFromSelection: {
    enabled: boolean;
    command:
      | { kind: "setRepeatTitleRowsFromSelection" }
      | { kind: "setRepeatTitleColumnsFromSelection" };
  };
  clear: {
    enabled: boolean;
    command:
      | { kind: "clearRepeatTitleRows" }
      | { kind: "clearRepeatTitleColumns" };
  };
}

export interface SpreadsheetPrintRepeatTitlesReadModel {
  rows: SpreadsheetPrintRepeatTitleAxisReadModel;
  columns: SpreadsheetPrintRepeatTitleAxisReadModel;
  clearAll: {
    enabled: boolean;
    command: { kind: "clearRepeatTitles" };
  };
}

export type SpreadsheetPrintHeaderFooterLocation = "header" | "footer";
export type SpreadsheetPrintHeaderFooterAlignment = "left" | "center" | "right";

export interface SpreadsheetPrintHeaderFooterFieldReadModel {
  location: SpreadsheetPrintHeaderFooterLocation;
  alignment: SpreadsheetPrintHeaderFooterAlignment;
  field?: WorksheetHeaderFooterField;
  clear: {
    enabled: boolean;
    command: {
      kind: "clearHeaderFooterField";
      location: SpreadsheetPrintHeaderFooterLocation;
      alignment: SpreadsheetPrintHeaderFooterAlignment;
    };
  };
}

export interface SpreadsheetPrintHeaderFooterReadModel {
  header: Record<
    SpreadsheetPrintHeaderFooterAlignment,
    SpreadsheetPrintHeaderFooterFieldReadModel
  >;
  footer: Record<
    SpreadsheetPrintHeaderFooterAlignment,
    SpreadsheetPrintHeaderFooterFieldReadModel
  >;
  clearAll: {
    enabled: boolean;
    command: { kind: "clearHeaderFooter" };
  };
}

export type SpreadsheetPrintCommand =
  | { kind: "setPrintScope"; scope: SpreadsheetPrintScope }
  | { kind: "setActiveSheetPrintSettings"; settings: Partial<WorksheetPrintSettings> }
  | { kind: "setPrintAreaFromSelection" }
  | { kind: "clearPrintArea" }
  | {
      kind: "addManualPageBreak";
      axis: SpreadsheetPrintPageBreakAxis;
      index: number;
    }
  | {
      kind: "moveManualPageBreak";
      axis: SpreadsheetPrintPageBreakAxis;
      fromIndex: number;
      toIndex: number;
    }
  | {
      kind: "removeManualPageBreak";
      axis: SpreadsheetPrintPageBreakAxis;
      index: number;
    }
  | { kind: "clearManualPageBreaks" }
  | { kind: "setRepeatTitleRowsFromSelection" }
  | { kind: "setRepeatTitleColumnsFromSelection" }
  | { kind: "clearRepeatTitleRows" }
  | { kind: "clearRepeatTitleColumns" }
  | { kind: "clearRepeatTitles" }
  | {
      kind: "setHeaderFooterField";
      location: SpreadsheetPrintHeaderFooterLocation;
      alignment: SpreadsheetPrintHeaderFooterAlignment;
      field: WorksheetHeaderFooterField;
    }
  | {
      kind: "clearHeaderFooterField";
      location: SpreadsheetPrintHeaderFooterLocation;
      alignment: SpreadsheetPrintHeaderFooterAlignment;
    }
  | { kind: "clearHeaderFooter" };

export interface SpreadsheetPrintSessionApi {
  getReadModel(): SpreadsheetPrintReadModel;
  getPageLayoutReadModel(): SpreadsheetPageLayoutReadModel | null;
  getPrintAreaReadModel(): SpreadsheetPrintAreaReadModel;
  getPageBreakReadModel(): SpreadsheetPrintPageBreakReadModel;
  getRepeatTitlesReadModel(): SpreadsheetPrintRepeatTitlesReadModel;
  getHeaderFooterReadModel(): SpreadsheetPrintHeaderFooterReadModel;
  setScope(scope: SpreadsheetPrintScope): void;
  updateActiveSheetSettings(settings: Partial<WorksheetPrintSettings>): boolean;
  setPrintAreaFromSelection(): boolean;
  clearPrintArea(): boolean;
  addManualPageBreak(axis: SpreadsheetPrintPageBreakAxis, index: number): boolean;
  moveManualPageBreak(
    axis: SpreadsheetPrintPageBreakAxis,
    fromIndex: number,
    toIndex: number,
  ): boolean;
  removeManualPageBreak(axis: SpreadsheetPrintPageBreakAxis, index: number): boolean;
  clearManualPageBreaks(): boolean;
  setRepeatTitleRowsFromSelection(): boolean;
  setRepeatTitleColumnsFromSelection(): boolean;
  clearRepeatTitleRows(): boolean;
  clearRepeatTitleColumns(): boolean;
  clearRepeatTitles(): boolean;
  setHeaderFooterField(
    location: SpreadsheetPrintHeaderFooterLocation,
    alignment: SpreadsheetPrintHeaderFooterAlignment,
    field: WorksheetHeaderFooterField,
  ): boolean;
  clearHeaderFooterField(
    location: SpreadsheetPrintHeaderFooterLocation,
    alignment: SpreadsheetPrintHeaderFooterAlignment,
  ): boolean;
  clearHeaderFooter(): boolean;
  execute(command: SpreadsheetPrintCommand): boolean;
  dispatch(command: unknown): boolean;
}

interface PrintSessionState {
  activeSheetId: string;
  printScope: SpreadsheetPrintScope;
  selection: SelectionState;
}

export interface PrintSessionContext {
  readonly engine: SpreadsheetEngine;
  getState(): PrintSessionState;
  setState(partial: Partial<PrintSessionState>): void;
  createCellReadContext(): CellReadContext;
  getEffectiveCellData(
    sheetId: string,
    row: number,
    col: number,
    context: CellReadContext,
  ): WorkbookReadView<CellData> | undefined;
  withDocumentHistoryResult<T>(
    action: () => T,
    shouldRecord?: (result: T) => boolean,
  ): T;
}

function indexInRange(index: number, range: WorksheetPrintTitleRange | undefined): boolean {
  return range !== undefined && index >= range.start && index <= range.end;
}

function coordInPrintRegionOrTitles(
  row: number,
  col: number,
  bounds: RectBounds,
  settings: WorksheetPrintSettings,
): boolean {
  const rowIncluded = (
    row >= bounds.topLeft.row && row <= bounds.bottomRight.row
  ) || indexInRange(row, settings.repeatRows);
  const columnIncluded = (
    col >= bounds.topLeft.col && col <= bounds.bottomRight.col
  ) || indexInRange(col, settings.repeatColumns);
  return rowIncluded && columnIncluded;
}

function mergeIntersectsPrintRegionOrTitles(
  merge: MergeRegion,
  bounds: RectBounds,
  settings: WorksheetPrintSettings,
): boolean {
  const normalized = normalizeBounds(merge);
  const rowsIntersectRegion = normalized.topLeft.row <= bounds.bottomRight.row
    && normalized.bottomRight.row >= bounds.topLeft.row;
  const columnsIntersectRegion = normalized.topLeft.col <= bounds.bottomRight.col
    && normalized.bottomRight.col >= bounds.topLeft.col;
  const rowsIntersectTitles = settings.repeatRows !== undefined
    && normalized.topLeft.row <= settings.repeatRows.end
    && normalized.bottomRight.row >= settings.repeatRows.start;
  const columnsIntersectTitles = settings.repeatColumns !== undefined
    && normalized.topLeft.col <= settings.repeatColumns.end
    && normalized.bottomRight.col >= settings.repeatColumns.start;
  return (rowsIntersectRegion || rowsIntersectTitles)
    && (columnsIntersectRegion || columnsIntersectTitles);
}

function mergeHasVisibleAxes(
  merge: MergeRegion,
  hiddenRows: Record<number, boolean> | undefined,
  filteredRows: Record<number, boolean> | undefined,
  hiddenColumns: Record<number, boolean> | undefined,
): boolean {
  const bounds = normalizeBounds(merge);
  let hasVisibleRow = false;
  let hasVisibleColumn = false;
  for (let row = bounds.topLeft.row; row <= bounds.bottomRight.row; row += 1) {
    if (!hiddenRows?.[row] && !filteredRows?.[row]) {
      hasVisibleRow = true;
      break;
    }
  }
  for (let col = bounds.topLeft.col; col <= bounds.bottomRight.col; col += 1) {
    if (!hiddenColumns?.[col]) {
      hasVisibleColumn = true;
      break;
    }
  }
  return hasVisibleRow && hasVisibleColumn;
}

function getSheetRegions(
  context: PrintSessionContext,
  sheetId: string,
  scope: SpreadsheetPrintScope,
  settings: WorksheetPrintSettings,
): RectBounds[] {
  if (scope === "selection") {
    return context.getState().selection.ranges.map((range) => normalizeBounds(range));
  }
  if (settings.printArea && settings.printArea.length > 0) {
    return settings.printArea.map((range) => normalizeBounds(range));
  }
  const candidates: RectBounds[] = [];
  const usedRange = context.engine.getUsedRange(sheetId);
  if (usedRange) candidates.push(usedRange);
  for (const table of Object.values(context.engine.getState().tables)) {
    if (table.sheetId === sheetId) candidates.push(normalizeBounds(table.range));
  }
  for (const pivotTable of Object.values(context.engine.getPivotTables())) {
    if (pivotTable.sheetId !== sheetId) continue;
    const resultRegion = context.engine.getPivotTableResultState(pivotTable.id)?.region;
    if (resultRegion) candidates.push(normalizeBounds(resultRegion.range));
  }
  for (const object of context.engine.getSheetObjects(sheetId)) {
    candidates.push({
      topLeft: { ...object.anchor.cell },
      bottomRight: { ...object.anchor.cell },
    });
  }
  const automaticBounds = candidates.reduce<RectBounds | null>(
    (bounds, candidate) => bounds ? unionBounds(bounds, candidate) : candidate,
    null,
  );
  return [automaticBounds ?? {
    topLeft: { row: 0, col: 0 },
    bottomRight: { row: 0, col: 0 },
  }];
}

function getManualPageBreaks(
  settings: WorksheetPrintSettings,
  axis: SpreadsheetPrintPageBreakAxis,
): number[] {
  return axis === "row"
    ? [...(settings.manualRowBreaks ?? [])]
    : [...(settings.manualColumnBreaks ?? [])];
}

function getManualPageBreakSettings(
  axis: SpreadsheetPrintPageBreakAxis,
  breaks: number[] | undefined,
): Partial<WorksheetPrintSettings> {
  return axis === "row"
    ? { manualRowBreaks: breaks }
    : { manualColumnBreaks: breaks };
}

function getSelectionAxisRange(
  selection: SelectionState,
  axis: SpreadsheetPrintPageBreakAxis,
): WorksheetPrintTitleRange | undefined {
  if (selection.ranges.length === 0) return undefined;
  const bounds = selection.ranges.map(normalizeBounds);
  const starts = bounds.map((range) => axis === "row"
    ? range.topLeft.row
    : range.topLeft.col);
  const ends = bounds.map((range) => axis === "row"
    ? range.bottomRight.row
    : range.bottomRight.col);
  return {
    start: Math.min(...starts),
    end: Math.max(...ends),
  };
}

const HEADER_FOOTER_ALIGNMENTS: readonly SpreadsheetPrintHeaderFooterAlignment[] = [
  "left",
  "center",
  "right",
];

function cloneHeaderFooterField(
  field: WorksheetHeaderFooterField | undefined,
): WorksheetHeaderFooterField | undefined {
  return field?.kind === "text" ? { kind: "text", text: field.text } : field ? { ...field } : undefined;
}

function createHeaderFooterLocationReadModel(
  location: SpreadsheetPrintHeaderFooterLocation,
  sections: WorksheetHeaderFooterSections | undefined,
): Record<SpreadsheetPrintHeaderFooterAlignment, SpreadsheetPrintHeaderFooterFieldReadModel> {
  return Object.fromEntries(HEADER_FOOTER_ALIGNMENTS.map((alignment) => {
    const field = cloneHeaderFooterField(sections?.[alignment]);
    return [alignment, {
      location,
      alignment,
      ...(field ? { field } : {}),
      clear: {
        enabled: field !== undefined,
        command: { kind: "clearHeaderFooterField", location, alignment },
      },
    }];
  })) as Record<
    SpreadsheetPrintHeaderFooterAlignment,
    SpreadsheetPrintHeaderFooterFieldReadModel
  >;
}

function withHeaderFooterField(
  current: WorksheetHeaderFooter | undefined,
  location: SpreadsheetPrintHeaderFooterLocation,
  alignment: SpreadsheetPrintHeaderFooterAlignment,
  field: WorksheetHeaderFooterField | undefined,
): WorksheetHeaderFooter | undefined {
  const sections = { ...(current?.[location] ?? {}) };
  if (field) sections[alignment] = cloneHeaderFooterField(field);
  else delete sections[alignment];
  const next = { ...(current ?? {}) };
  if (Object.keys(sections).length > 0) next[location] = sections;
  else delete next[location];
  return next.header || next.footer ? next : undefined;
}

export class PrintSessionFacet implements SpreadsheetPrintSessionApi {
  constructor(private readonly context: PrintSessionContext) {}

  getPrintAreaReadModel(): SpreadsheetPrintAreaReadModel {
    const state = this.context.getState();
    const settings = this.context.engine.getWorksheetPrintSettings(state.activeSheetId);
    const printArea = settings?.printArea ?? [];
    return {
      ranges: printArea.map((range) => ({
        start: { ...range.start },
        end: { ...range.end },
      })),
      rangeText: printArea.map(formatCellRange).join(", "),
      setFromSelection: {
        enabled: state.selection.ranges.length > 0,
        command: { kind: "setPrintAreaFromSelection" },
      },
      clear: {
        enabled: printArea.length > 0,
        command: { kind: "clearPrintArea" },
      },
    };
  }

  getPageBreakReadModel(): SpreadsheetPrintPageBreakReadModel {
    const state = this.context.getState();
    const settings = this.context.engine.getWorksheetPrintSettings(state.activeSheetId);
    const rowBreaks = settings?.manualRowBreaks ?? [];
    const columnBreaks = settings?.manualColumnBreaks ?? [];
    const { activeCell } = state.selection;
    const rows = this.context.engine.getState().config.rows;
    const cols = this.context.engine.getState().config.cols;
    return {
      rowLimit: rows,
      columnLimit: cols,
      rowBreaks: rowBreaks.map((index) => ({
        axis: "row",
        index,
        label: String(index + 1),
        removeCommand: { kind: "removeManualPageBreak", axis: "row", index },
      })),
      columnBreaks: columnBreaks.map((index) => ({
        axis: "column",
        index,
        label: colToLetter(index),
        removeCommand: { kind: "removeManualPageBreak", axis: "column", index },
      })),
      insertRowAtActiveCell: {
        enabled: activeCell.row > 0
          && activeCell.row < rows
          && !rowBreaks.includes(activeCell.row),
        command: { kind: "addManualPageBreak", axis: "row", index: activeCell.row },
      },
      insertColumnAtActiveCell: {
        enabled: activeCell.col > 0
          && activeCell.col < cols
          && !columnBreaks.includes(activeCell.col),
        command: { kind: "addManualPageBreak", axis: "column", index: activeCell.col },
      },
      clearAll: {
        enabled: rowBreaks.length > 0 || columnBreaks.length > 0,
        command: { kind: "clearManualPageBreaks" },
      },
    };
  }

  getRepeatTitlesReadModel(): SpreadsheetPrintRepeatTitlesReadModel {
    const state = this.context.getState();
    const settings = this.context.engine.getWorksheetPrintSettings(state.activeSheetId);
    const repeatRows = settings?.repeatRows;
    const repeatColumns = settings?.repeatColumns;
    const canSet = state.selection.ranges.length > 0;
    return {
      rows: {
        ...(repeatRows ? { range: { ...repeatRows } } : {}),
        rangeText: repeatRows
          ? repeatRows.start === repeatRows.end
            ? String(repeatRows.start + 1)
            : `${repeatRows.start + 1}:${repeatRows.end + 1}`
          : "",
        setFromSelection: {
          enabled: canSet,
          command: { kind: "setRepeatTitleRowsFromSelection" },
        },
        clear: {
          enabled: repeatRows !== undefined,
          command: { kind: "clearRepeatTitleRows" },
        },
      },
      columns: {
        ...(repeatColumns ? { range: { ...repeatColumns } } : {}),
        rangeText: repeatColumns
          ? repeatColumns.start === repeatColumns.end
            ? colToLetter(repeatColumns.start)
            : `${colToLetter(repeatColumns.start)}:${colToLetter(repeatColumns.end)}`
          : "",
        setFromSelection: {
          enabled: canSet,
          command: { kind: "setRepeatTitleColumnsFromSelection" },
        },
        clear: {
          enabled: repeatColumns !== undefined,
          command: { kind: "clearRepeatTitleColumns" },
        },
      },
      clearAll: {
        enabled: repeatRows !== undefined || repeatColumns !== undefined,
        command: { kind: "clearRepeatTitles" },
      },
    };
  }

  getHeaderFooterReadModel(): SpreadsheetPrintHeaderFooterReadModel {
    const state = this.context.getState();
    const settings = this.context.engine.getWorksheetPrintSettings(state.activeSheetId);
    const headerFooter = settings?.headerFooter;
    return {
      header: createHeaderFooterLocationReadModel("header", headerFooter?.header),
      footer: createHeaderFooterLocationReadModel("footer", headerFooter?.footer),
      clearAll: {
        enabled: headerFooter !== undefined,
        command: { kind: "clearHeaderFooter" },
      },
    };
  }

  getReadModel(): SpreadsheetPrintReadModel {
    return this.createReadModel(this.context.getState().printScope);
  }

  getPageLayoutReadModel(): SpreadsheetPageLayoutReadModel | null {
    const state = this.context.getState();
    const document = this.context.engine.getState();
    const sheet = document.sheets[state.activeSheetId];
    const settings = this.context.engine.getWorksheetPrintSettings(state.activeSheetId);
    if (!sheet || !settings) return null;
    return {
      sheetId: state.activeSheetId,
      settings,
      regions: getSheetRegions(this.context, state.activeSheetId, "active-sheet", settings),
      columnWidths: { ...sheet.columnWidths },
      rowHeights: { ...sheet.rowHeights },
      hiddenColumns: {
        ...(sheet.hiddenColumns ?? {}),
        ...getWorksheetOutlineHiddenMap(sheet.columnGroups),
      },
      hiddenRows: {
        ...(sheet.hiddenRows ?? {}),
        ...getWorksheetOutlineHiddenMap(sheet.rowGroups),
      },
      filteredRows: { ...(sheet.filteredRows ?? {}) },
      rowLimit: document.config.rows,
      columnLimit: document.config.cols,
    };
  }

  private createReadModel(printScope: SpreadsheetPrintScope): SpreadsheetPrintReadModel {
    const state = this.context.getState();
    const document = this.context.engine.getState();
    const sheetIds = printScope === "workbook"
      ? document.sheetOrder.filter(
        (sheetId) => document.sheets[sheetId]?.visibility !== "hidden",
      )
      : [state.activeSheetId];
    const display = this.context.engine.getSettings();
    const resolveDisplay = createCellDisplayResolver(
      display.locale,
      display.dateOrderPreference,
      display.decimalSeparator,
      display.thousandsSeparator,
      display.functionLanguage,
    );

    const sheets = sheetIds.flatMap((sheetId): SpreadsheetPrintSheetReadModel[] => {
      const sheet = document.sheets[sheetId];
      const settings = this.context.engine.getWorksheetPrintSettings(sheetId);
      if (!sheet || !settings) return [];
      const hiddenRows = {
        ...(sheet.hiddenRows ?? {}),
        ...getWorksheetOutlineHiddenMap(sheet.rowGroups),
      };
      const hiddenColumns = {
        ...(sheet.hiddenColumns ?? {}),
        ...getWorksheetOutlineHiddenMap(sheet.columnGroups),
      };
      const regions = getSheetRegions(this.context, sheetId, printScope, settings);
      const cells: SpreadsheetPrintCellReadModel[] = [];
      const includedCellKeys = new Set<string>();
      const cellReadContext = this.context.createCellReadContext();
      for (const [key, cell] of Object.entries(sheet.cells)) {
        const { row, col } = parseKey(key);
        const merge = sheet.merges[key];
        const includedDirectly = regions.some((bounds) => coordInPrintRegionOrTitles(
          row,
          col,
          bounds,
          settings,
        ));
        const includedAsMergeAnchor = merge !== undefined
          && regions.some((bounds) => mergeIntersectsPrintRegionOrTitles(
            merge,
            bounds,
            settings,
          ));
        if (!includedDirectly && !includedAsMergeAnchor) continue;
        if (merge) {
          if (!mergeHasVisibleAxes(
            merge,
            hiddenRows,
            sheet.filteredRows,
            hiddenColumns,
          )) continue;
        } else if (
          hiddenColumns[col]
          || hiddenRows[row]
          || sheet.filteredRows?.[row]
        ) {
          continue;
        }
        const effectiveCell = this.context.getEffectiveCellData(
          sheetId,
          row,
          col,
          cellReadContext,
        ) ?? cell;
        const text = resolveDisplay(effectiveCell).text;
        const pivotTableStyle = createPivotTableCellStyleReadModel(
          this.context.engine,
          sheetId,
          row,
          col,
        );
        cells.push({
          row,
          col,
          text,
          textAlign: getCellDisplayTextAlign(effectiveCell),
          ...(effectiveCell.hyperlink ? { hyperlink: true } : {}),
          ...(effectiveCell.format ? { format: { ...effectiveCell.format } } : {}),
          ...(pivotTableStyle ? { pivotTableStyle } : {}),
        });
        includedCellKeys.add(key);
      }
      for (const pivotTable of Object.values(document.pivotTables)) {
        if (pivotTable.sheetId !== sheetId) continue;
        const resultWindow = this.context.engine.getPivotTableResultWindow(pivotTable.id);
        if (!resultWindow?.region || !resultWindow.layoutWindow) continue;
        for (const generatedCell of resultWindow.layoutWindow.cells) {
          const row = resultWindow.region.anchor.row + generatedCell.offset.row;
          const col = resultWindow.region.anchor.col + generatedCell.offset.col;
          const key = `${row},${col}`;
          if (includedCellKeys.has(key)) continue;
          if (!regions.some((bounds) => coordInPrintRegionOrTitles(
            row,
            col,
            bounds,
            settings,
          ))) continue;
          if (
            hiddenColumns[col]
            || hiddenRows[row]
            || sheet.filteredRows?.[row]
          ) continue;
          const effectiveCell = this.context.getEffectiveCellData(
            sheetId,
            row,
            col,
            cellReadContext,
          );
          if (!effectiveCell) continue;
          const pivotTableStyle = createPivotTableCellStyleReadModel(
            this.context.engine,
            sheetId,
            row,
            col,
          );
          cells.push({
            row,
            col,
            text: resolveDisplay(effectiveCell).text,
            textAlign: getCellDisplayTextAlign(effectiveCell),
            ...(effectiveCell.hyperlink ? { hyperlink: true } : {}),
            ...(effectiveCell.format ? { format: { ...effectiveCell.format } } : {}),
            ...(pivotTableStyle ? { pivotTableStyle } : {}),
          });
          includedCellKeys.add(key);
        }
      }
      const tables = Object.values(this.context.engine.getTables())
        .filter((table) => table.sheetId === sheetId);
      const sheetObjects = this.context.engine.getSheetObjects(sheetId)
        .filter((object) => regions.some((bounds) => coordInPrintRegionOrTitles(
          object.anchor.cell.row,
          object.anchor.cell.col,
          bounds,
          settings,
        )))
        .map((object): SpreadsheetPrintSheetObjectReadModel => ({
          object,
          ...(object.kind === "chart"
            ? { chartData: legacyChartPointData(this.context.engine.getResolvedChartData(object.id), object.chart?.type) }
            : {}),
        }));
      return [{
        sheetId,
        sheetName: sheet.name,
        settings,
        regions,
        columnWidths: { ...sheet.columnWidths },
        rowHeights: { ...sheet.rowHeights },
        hiddenColumns,
        hiddenRows,
        filteredRows: { ...(sheet.filteredRows ?? {}) },
        rowLimit: document.config.rows,
        columnLimit: document.config.cols,
        borderEdges: cloneBorderEdges(sheet.borderEdges),
        merges: Object.fromEntries(Object.entries(sheet.merges).map(([key, merge]) => [
          key,
          { start: { ...merge.start }, end: { ...merge.end } },
        ])),
        tables,
        sheetObjects,
        cells,
      }];
    });

    return {
      locale: display.locale,
      scope: printScope,
      scopeOptions: [
        { id: "selection", enabled: state.selection.ranges.length > 0 },
        { id: "active-sheet", enabled: true },
        {
          id: "workbook",
          enabled: document.sheetOrder.some(
            (sheetId) => document.sheets[sheetId]?.visibility !== "hidden",
          ),
        },
      ],
      activeSheetPrintArea: this.getPrintAreaReadModel(),
      activeSheetPageBreaks: this.getPageBreakReadModel(),
      activeSheetRepeatTitles: this.getRepeatTitlesReadModel(),
      activeSheetHeaderFooter: this.getHeaderFooterReadModel(),
      sheets,
    };
  }

  setScope(scope: SpreadsheetPrintScope): void {
    this.context.setState({ printScope: scope });
  }

  updateActiveSheetSettings(settings: Partial<WorksheetPrintSettings>): boolean {
    const { activeSheetId } = this.context.getState();
    return this.context.withDocumentHistoryResult(
      () => this.context.engine.setWorksheetPrintSettings(activeSheetId, settings),
      (changed) => changed,
    );
  }

  setPrintAreaFromSelection(): boolean {
    const ranges = this.context.getState().selection.ranges.map((range) => ({
      start: { ...range.start },
      end: { ...range.end },
    }));
    if (ranges.length === 0) return false;
    return this.updateActiveSheetSettings({ printArea: ranges });
  }

  clearPrintArea(): boolean {
    const { activeSheetId } = this.context.getState();
    const settings = this.context.engine.getWorksheetPrintSettings(activeSheetId);
    if (!settings?.printArea?.length) return false;
    return this.updateActiveSheetSettings({ printArea: undefined });
  }

  addManualPageBreak(axis: SpreadsheetPrintPageBreakAxis, index: number): boolean {
    const { activeSheetId } = this.context.getState();
    const settings = this.context.engine.getWorksheetPrintSettings(activeSheetId);
    const limit = axis === "row"
      ? this.context.engine.getState().config.rows
      : this.context.engine.getState().config.cols;
    if (!settings || !Number.isInteger(index) || index <= 0 || index >= limit) return false;
    const current = getManualPageBreaks(settings, axis);
    if (current.includes(index)) return false;
    return this.updateActiveSheetSettings(getManualPageBreakSettings(
      axis,
      [...current, index].sort((left, right) => left - right),
    ));
  }

  moveManualPageBreak(
    axis: SpreadsheetPrintPageBreakAxis,
    fromIndex: number,
    toIndex: number,
  ): boolean {
    const { activeSheetId } = this.context.getState();
    const settings = this.context.engine.getWorksheetPrintSettings(activeSheetId);
    const limit = axis === "row"
      ? this.context.engine.getState().config.rows
      : this.context.engine.getState().config.cols;
    if (
      !settings
      || !Number.isInteger(fromIndex)
      || !Number.isInteger(toIndex)
      || toIndex <= 0
      || toIndex >= limit
      || fromIndex === toIndex
    ) return false;
    const current = getManualPageBreaks(settings, axis);
    if (!current.includes(fromIndex) || current.includes(toIndex)) return false;
    return this.updateActiveSheetSettings(getManualPageBreakSettings(
      axis,
      current.map((index) => index === fromIndex ? toIndex : index)
        .sort((left, right) => left - right),
    ));
  }

  removeManualPageBreak(axis: SpreadsheetPrintPageBreakAxis, index: number): boolean {
    const { activeSheetId } = this.context.getState();
    const settings = this.context.engine.getWorksheetPrintSettings(activeSheetId);
    if (!settings) return false;
    const current = getManualPageBreaks(settings, axis);
    if (!current.includes(index)) return false;
    const next = current.filter((candidate) => candidate !== index);
    return this.updateActiveSheetSettings(getManualPageBreakSettings(
      axis,
      next.length > 0 ? next : undefined,
    ));
  }

  clearManualPageBreaks(): boolean {
    const { activeSheetId } = this.context.getState();
    const settings = this.context.engine.getWorksheetPrintSettings(activeSheetId);
    if (!settings?.manualRowBreaks?.length && !settings?.manualColumnBreaks?.length) {
      return false;
    }
    return this.updateActiveSheetSettings({
      manualRowBreaks: undefined,
      manualColumnBreaks: undefined,
    });
  }

  setRepeatTitleRowsFromSelection(): boolean {
    const range = getSelectionAxisRange(this.context.getState().selection, "row");
    return range ? this.updateActiveSheetSettings({ repeatRows: range }) : false;
  }

  setRepeatTitleColumnsFromSelection(): boolean {
    const range = getSelectionAxisRange(this.context.getState().selection, "column");
    return range ? this.updateActiveSheetSettings({ repeatColumns: range }) : false;
  }

  clearRepeatTitleRows(): boolean {
    const { activeSheetId } = this.context.getState();
    const settings = this.context.engine.getWorksheetPrintSettings(activeSheetId);
    return settings?.repeatRows
      ? this.updateActiveSheetSettings({ repeatRows: undefined })
      : false;
  }

  clearRepeatTitleColumns(): boolean {
    const { activeSheetId } = this.context.getState();
    const settings = this.context.engine.getWorksheetPrintSettings(activeSheetId);
    return settings?.repeatColumns
      ? this.updateActiveSheetSettings({ repeatColumns: undefined })
      : false;
  }

  clearRepeatTitles(): boolean {
    const { activeSheetId } = this.context.getState();
    const settings = this.context.engine.getWorksheetPrintSettings(activeSheetId);
    if (!settings?.repeatRows && !settings?.repeatColumns) return false;
    return this.updateActiveSheetSettings({
      repeatRows: undefined,
      repeatColumns: undefined,
    });
  }

  setHeaderFooterField(
    location: SpreadsheetPrintHeaderFooterLocation,
    alignment: SpreadsheetPrintHeaderFooterAlignment,
    field: WorksheetHeaderFooterField,
  ): boolean {
    const { activeSheetId } = this.context.getState();
    const settings = this.context.engine.getWorksheetPrintSettings(activeSheetId);
    if (!settings) return false;
    return this.updateActiveSheetSettings({
      headerFooter: withHeaderFooterField(
        settings.headerFooter,
        location,
        alignment,
        field,
      ),
    });
  }

  clearHeaderFooterField(
    location: SpreadsheetPrintHeaderFooterLocation,
    alignment: SpreadsheetPrintHeaderFooterAlignment,
  ): boolean {
    const { activeSheetId } = this.context.getState();
    const settings = this.context.engine.getWorksheetPrintSettings(activeSheetId);
    if (!settings?.headerFooter?.[location]?.[alignment]) return false;
    return this.updateActiveSheetSettings({
      headerFooter: withHeaderFooterField(
        settings.headerFooter,
        location,
        alignment,
        undefined,
      ),
    });
  }

  clearHeaderFooter(): boolean {
    const { activeSheetId } = this.context.getState();
    const settings = this.context.engine.getWorksheetPrintSettings(activeSheetId);
    return settings?.headerFooter
      ? this.updateActiveSheetSettings({ headerFooter: undefined })
      : false;
  }

  execute(command: SpreadsheetPrintCommand): boolean {
    if (command.kind === "setPrintScope") {
      this.setScope(command.scope);
      return true;
    }
    if (command.kind === "setActiveSheetPrintSettings") {
      return this.updateActiveSheetSettings(command.settings);
    }
    switch (command.kind) {
      case "setPrintAreaFromSelection":
        return this.setPrintAreaFromSelection();
      case "clearPrintArea":
        return this.clearPrintArea();
      case "addManualPageBreak":
        return this.addManualPageBreak(command.axis, command.index);
      case "moveManualPageBreak":
        return this.moveManualPageBreak(command.axis, command.fromIndex, command.toIndex);
      case "removeManualPageBreak":
        return this.removeManualPageBreak(command.axis, command.index);
      case "clearManualPageBreaks":
        return this.clearManualPageBreaks();
      case "setRepeatTitleRowsFromSelection":
        return this.setRepeatTitleRowsFromSelection();
      case "setRepeatTitleColumnsFromSelection":
        return this.setRepeatTitleColumnsFromSelection();
      case "clearRepeatTitleRows":
        return this.clearRepeatTitleRows();
      case "clearRepeatTitleColumns":
        return this.clearRepeatTitleColumns();
      case "clearRepeatTitles":
        return this.clearRepeatTitles();
      case "setHeaderFooterField":
        return this.setHeaderFooterField(
          command.location,
          command.alignment,
          command.field,
        );
      case "clearHeaderFooterField":
        return this.clearHeaderFooterField(command.location, command.alignment);
      case "clearHeaderFooter":
        return this.clearHeaderFooter();
    }
  }

  dispatch(command: unknown): boolean {
    if (!isSpreadsheetPrintCommand(command)) return false;
    return this.execute(command);
  }
}

function isSpreadsheetPrintCommand(command: unknown): command is SpreadsheetPrintCommand {
  if (!command || typeof command !== "object" || !("kind" in command)) return false;
  if (command.kind === "setPrintScope") {
    return "scope" in command
      && (command.scope === "selection"
        || command.scope === "active-sheet"
        || command.scope === "workbook");
  }
  if (command.kind === "setPrintAreaFromSelection" || command.kind === "clearPrintArea") {
    return true;
  }
  if (command.kind === "clearManualPageBreaks") return true;
  if (
    command.kind === "setRepeatTitleRowsFromSelection"
    || command.kind === "setRepeatTitleColumnsFromSelection"
    || command.kind === "clearRepeatTitleRows"
    || command.kind === "clearRepeatTitleColumns"
    || command.kind === "clearRepeatTitles"
  ) return true;
  if (command.kind === "clearHeaderFooter") return true;
  if (
    command.kind === "clearHeaderFooterField"
    || command.kind === "setHeaderFooterField"
  ) {
    if (
      !("location" in command)
      || (command.location !== "header" && command.location !== "footer")
      || !("alignment" in command)
      || !HEADER_FOOTER_ALIGNMENTS.includes(command.alignment as SpreadsheetPrintHeaderFooterAlignment)
    ) return false;
    return command.kind === "clearHeaderFooterField"
      || ("field" in command && isWorksheetHeaderFooterField(command.field));
  }
  if (
    command.kind === "addManualPageBreak"
    || command.kind === "removeManualPageBreak"
  ) {
    return "axis" in command
      && (command.axis === "row" || command.axis === "column")
      && "index" in command
      && Number.isInteger(command.index);
  }
  if (command.kind === "moveManualPageBreak") {
    return "axis" in command
      && (command.axis === "row" || command.axis === "column")
      && "fromIndex" in command
      && Number.isInteger(command.fromIndex)
      && "toIndex" in command
      && Number.isInteger(command.toIndex);
  }
  return command.kind === "setActiveSheetPrintSettings"
    && "settings" in command
    && typeof command.settings === "object"
    && command.settings !== null;
}

function isWorksheetHeaderFooterField(value: unknown): value is WorksheetHeaderFooterField {
  if (!value || typeof value !== "object" || !("kind" in value)) return false;
  if (value.kind === "text") return "text" in value && typeof value.text === "string";
  return value.kind === "page-number"
    || value.kind === "page-count"
    || value.kind === "workbook-name"
    || value.kind === "sheet-name"
    || value.kind === "date"
    || value.kind === "time";
}
