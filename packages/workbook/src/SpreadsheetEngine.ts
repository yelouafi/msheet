import type {
  BorderStyle,
  CellCoord,
  CellData,
  CellFormat,
  CellRange,
  CellSource,
  CellValue,
  ChartDataSource,
  ChartDataOptions,
  ChartRangeReference,
  ChartSheetObjectSpec,
  ConditionalFormatRule,
  NamedRange,
  ResolvedChartData,
  ResolvedChartSeries,
  SelectionRange,
  SheetObject,
  SheetObjectAnchor,
  SpreadsheetTable,
  SpreadsheetTableColumn,
  SpreadsheetTableFilter,
  SpreadsheetTableStyleOptions,
  SpreadsheetTableTotalFunction,
  Worksheet,
  WorksheetColorTarget,
} from "@msheet/core/types";
import {
  areBoundsEqual,
  boundsToRegion,
  doBoundsIntersect,
  normalizeBounds,
  type RectBounds,
} from "@msheet/core/bounds";
import { cellKey, colToLetter, sheetCellKey } from "@msheet/core/cell-address";
import { isError } from "@msheet/core/errors";
import { DEFAULT_COLS, DEFAULT_ROWS, MIN_ROW_HEIGHT } from "@msheet/core/spreadsheet-defaults";
import type { SpreadsheetDocumentState } from "./document-state";
import {
  createEmptyFormulaRecalcPlan,
  type FormulaRecalcPlan,
  parseInput,
  recalculate,
  rebuildFormulaRecalcPlan,
  syncFormulaRecalcPlanCell,
} from "./recalc";
import {
  type DocumentSnapshot,
  cloneDocument,
} from "./document-snapshot";
import {
  cloneFilterCriterion,
  cloneWorksheetFilter,
  evaluateWorksheetFilterRegions,
  getCellColorValue,
  getWorksheetFilterRegionsForSheet,
  getWorksheetFilterValueKey,
  normalizeWorksheetColor,
  worksheetFilterCriteriaEqual,
} from "@msheet/core/worksheet-filters";
import {
  cloneCellFormat,
  mergeCellFormats,
  normalizeSheetCellFormats,
} from "@msheet/core/cell-format";
import {
  normalizeConditionalFormatRule,
  normalizeConditionalFormatRules,
  normalizeSheetConditionalFormats,
  type ConditionalFormatNormalizationOptions,
  type ConditionalFormatRuleInput,
} from "@msheet/conditional-formatting";
import {
  normalizeDocumentCustomColors,
  rememberDocumentCustomColor,
} from "@msheet/core/document-colors";
import {
  createFormulaFunctionRegistry,
  FormulaFunctionRegistry,
  buildCommittedCellInput,
  invalidateTableColumnRefsInFormula,
  isFormulaInput,
  refreshCommittedCellInput,
  renameTableColumnRefsInFormula,
  renameSheetRefsInFormula,
  renameTableRefsInFormula,
} from "@msheet/formula-language";
import type { FormulaFunctionPack } from "@msheet/formula/function-pack";
import {
  createBorderStyle,
  getOwnerCellForBorderEdge,
  normalizeBorderEdge,
  parseBorderEdgeKey,
  withBorderEdgeContribution,
  type BorderEdgeOwner,
} from "@msheet/core/borders";
import {
  createNamedRange,
  isValidNamedRangeName,
  normalizeNamedRangeKey,
  type NamedRangeInput,
} from "@msheet/core/named-ranges";
import {
  cloneSpreadsheetTables,
  createSpreadsheetTableColumnNames,
  createSpreadsheetTableColumns,
  doSpreadsheetTableRangesOverlap,
  findSpreadsheetTableByName,
  getSpreadsheetTableBounds,
  getSpreadsheetTableColumnDataBodyBounds,
  getSpreadsheetTableDataBodyBounds,
  getSpreadsheetTableFilterBounds,
  getSpreadsheetTableTotalRowIndex,
  isValidSpreadsheetTableName,
  normalizeSpreadsheetTableBounds,
  normalizeSpreadsheetTableNameKey,
  normalizeSpreadsheetTableStyleOptions,
  type SpreadsheetTableInput,
} from "@msheet/core/tables";
import {
  cloneSheetObject,
  cloneSheetObjects,
  normalizeSheetObjectAnchor,
  type SheetObjectAnchorInput,
} from "@msheet/core/sheet-objects";
import {
  cloneChartDataSource,
  normalizeChartDataSource,
  normalizeChartSpec,
} from "@msheet/core/charts";
import {
  applyStructuralEditToWorkbook,
  type StructuralEdit,
} from "./structural";
import {
  resolveChartCellLabel,
  resolveChartRangeLabels,
  resolveChartRangeValues,
  resolveNamedRangeChartData,
  resolveRangeChartData,
  resolveTableChartData,
  type ResolveRangeChartDataOptions,
} from "./chart-data-resolver";
import {
  clonePivotBlockingRegion,
  clonePivotDefinition,
  clonePivotSource,
  clonePivotSources,
  clonePivotTableResultState,
  cloneSpreadsheetPivotTable,
  cloneSpreadsheetPivotTables,
  computePivotResult,
  computePivotTabularLayout,
  createPivotGeneratedRegion,
  PivotComputationError,
  PivotSourceResolutionError,
  resolvePivotSource as resolvePivotSourceData,
  type CreatePivotTableInput,
  type PivotBlockingRegion,
  type PivotDefinition,
  type PivotGeneratedRegion,
  type PivotRefreshError,
  type PivotRangeSource,
  type PivotSource,
  type PivotSourceId,
  type PivotSourceUpdateResult,
  type PivotTableDestination,
  type PivotTableId,
  type PivotTableRefreshResult,
  type PivotTableResultState,
  type PivotTabularLayout,
  type PivotTabularLayoutCell,
  type ResolvedPivotSource,
  type SpreadsheetPivotTable,
} from "./pivot";
import { clonePivotCellValue } from "./pivot/value";
import type { NumericBackend } from "@msheet/core/numeric";
import { isNumericValue, numberBackend, numericToApproxNumber } from "@msheet/core/numeric";
import type { DateOrderPreference } from "@msheet/core/temporal";
import type { SpreadsheetSettings } from "./settings";
import { normalizeCurrencySetting, normalizeLocaleSetting, normalizeSeparatorSetting } from "./settings";
import {
  canMergeBounds,
  ensureSheetMerges,
  expandBoundsToMergedRegions,
  findIntersectingMerges,
  getMergeTargets,
  getMergeInfo as lookupMergeInfo,
  resolveMergeAnchor,
  type MergeCommandResult,
  type MergeSelectionMode,
} from "@msheet/core/merges";
import type { FormulaLanguageSetting } from "@msheet/formula/formula-locale";
import { normalizeFunctionLanguageSetting, resolveFormulaLocale } from "@msheet/formula/formula-locale";
import type {
  WorksheetFilter,
  WorksheetFilterCriterion,
  WorksheetFilterSort,
  WorksheetFilterTarget,
} from "@msheet/core/types";
import { translateFormulaReferences } from "@msheet/formula-language";
import {
  resolveSpreadsheetGoToTarget,
  type SpreadsheetGoToResult,
} from "./go-to";
import {
  findNextSpreadsheetCell,
  findSpreadsheetCells,
  type SpreadsheetFindMatch,
  type SpreadsheetFindNextResult,
  type SpreadsheetFindOptions,
} from "./find";
import {
  findWorksheetCellsByKind,
  findWorksheetVisibleCells,
  getWorksheetCurrentRegion,
  getWorksheetLastUsedCell,
  getWorksheetUsedRange,
  type SpreadsheetSpecialCellOptions,
  type SpreadsheetSpecialCellKind,
} from "./regions";

export interface PersistenceAdapter {
  load(): PersistedState | null;
  save(state: PersistedState): void;
}

export interface PersistedState {
  sheets: Record<string, Worksheet>;
  sheetOrder: string[];
  config?: { rows?: number; cols?: number };
  namedRanges?: Record<string, NamedRange>;
  tables?: Record<string, SpreadsheetTable>;
  pivotSources?: Record<PivotSourceId, PivotSource>;
  pivotTables?: Record<PivotTableId, SpreadsheetPivotTable>;
  sheetObjects?: Record<string, SheetObject>;
  locale?: string;
  functionLanguage?: FormulaLanguageSetting;
  dateOrderPreference?: DateOrderPreference;
  decimalSeparator?: string;
  thousandsSeparator?: string;
  currencySymbol?: string;
  customColors?: string[];
}

export interface EngineOptions {
  persistence?: PersistenceAdapter | null;
  rows?: number;
  cols?: number;
  numericBackend?: NumericBackend;
  locale?: string;
  functionLanguage?: FormulaLanguageSetting;
  dateOrderPreference?: DateOrderPreference;
  decimalSeparator?: string;
  thousandsSeparator?: string;
  currencySymbol?: string;
  includeDefaultFormulaFunctionPacks?: boolean;
  /**
   * @deprecated Use includeDefaultFormulaFunctionPacks.
   */
  includeBuiltinFormulaFunctionPacks?: boolean;
  formulaFunctionPacks?: readonly FormulaFunctionPack[];
}

function normalizeGridDimension(value: number | undefined, fallback: number): number {
  if (typeof value !== "number" || !Number.isFinite(value)) return fallback;
  return Math.max(1, Math.floor(value));
}

interface ParseCellInputOptions {
  format?: CellFormat | undefined;
  formulaMode?: "user" | "canonical";
}

interface CellWriteBase {
  sheetId: string;
  row: number;
  col: number;
}

export type CellWrite =
  | (CellWriteBase & {
      kind: "input";
      input: string;
      format?: CellFormat | undefined;
      formulaMode?: "user" | "canonical";
    })
  | (CellWriteBase & {
      kind: "value-input";
      displayText: string;
      fallback?: {
        value: CellValue;
        source: Exclude<CellSource, { kind: "formula" }>;
      } | undefined;
      format?: CellFormat | undefined;
    })
  | (CellWriteBase & {
      kind: "clear-input";
    })
  | (CellWriteBase & {
      kind: "delete";
    })
  | (CellWriteBase & {
      kind: "format";
      format?: CellFormat | undefined;
    });

type CellValueInputFallback = NonNullable<Extract<CellWrite, { kind: "value-input" }>["fallback"]>;

export interface ColumnWidthWrite {
  col: number;
  width: number | null;
}

export type { NamedRangeInput } from "@msheet/core/named-ranges";
export type { SpreadsheetTableInput } from "@msheet/core/tables";

export interface CreateSpreadsheetTableOptions {
  name?: string;
  hasHeaders?: boolean;
}

export interface SpreadsheetTableRemoveDuplicatesResult {
  table: SpreadsheetTable;
  removedRowCount: number;
  uniqueRowCount: number;
}

export interface SpreadsheetTableSortKey {
  columnIndex: number;
  order: "asc" | "desc";
}

export interface SpreadsheetTableSortResult {
  table: SpreadsheetTable;
  sortKeys: SpreadsheetTableSortKey[];
  rowOrderChanged: boolean;
  sortStateChanged: boolean;
}

export type Listener = () => void;

export interface WriteCellsOptions {
  recalc?: boolean;
  formulaPlan?: "preserve" | "rebuild";
  reapplyFilters?: boolean;
}

export interface PivotProtectedCellError {
  code: "protectedPivotTableRegion";
  message: string;
  pivotTableId: PivotTableId;
  sheetId: string;
  coord: CellCoord;
  range: CellRange;
}

export type CellWriteResult =
  | { ok: true }
  | {
      ok: false;
      error: PivotProtectedCellError;
    };

interface DocumentMutationOptions extends WriteCellsOptions {
  dirtyFormulaRoots?: Iterable<string>;
}

interface RowStructuralTableOverride {
  tableId: string;
  bounds: RectBounds;
}

interface ColumnStructuralTableOverride {
  tableId: string;
  bounds: RectBounds;
}

type RowStructuralEditKind = "insert" | "delete";

interface TableBodyRowMetrics {
  bounds: RectBounds;
  bodyStartRow: number;
  bodyRowCount: number;
}

interface PivotGeneratedCellMatch {
  pivotTableId: PivotTableId;
  cell: PivotTabularLayoutCell;
  region: PivotGeneratedRegion;
}

interface TableColumnRename {
  oldName: string;
  newName: string;
}

interface DeletedTableColumnInvalidation {
  tableId: string;
  tableName: string;
  columnNames: string[];
}

interface ComputedPivotArtifacts {
  result: ReturnType<typeof computePivotResult>;
  layout: PivotTabularLayout;
  region: PivotGeneratedRegion;
}

interface PivotDependencyPreflightOptions {
  excludeActivePivotTableIds?: ReadonlySet<PivotTableId>;
}

interface PivotPlacementPreflightOptions {
  excludePivotTableIds?: ReadonlySet<PivotTableId>;
  proposedRegions?: readonly {
    pivotTableId: PivotTableId;
    region: PivotGeneratedRegion;
  }[];
  sourceOverride?: PivotSource;
}

interface TableAutoExpansionCellEdit {
  sheetId: string;
  coord: CellCoord;
}

interface TableAutoExpansionCandidate {
  table: SpreadsheetTable;
  direction: "row" | "column";
  index: number;
}

interface TableAutoExpansionPlan {
  table: SpreadsheetTable;
  originalBounds: RectBounds;
  rowIndexes: Set<number>;
  columnIndexes: Set<number>;
}

interface TableCalculatedColumnCellEdit {
  sheetId: string;
  coord: CellCoord;
  kind: "formula" | "nonFormula";
}

function boundsToCellRange(bounds: RectBounds, sheet?: string): CellRange {
  return {
    start: { ...bounds.topLeft },
    end: { ...bounds.bottomRight },
    ...(sheet ? { sheet } : {}),
  };
}

const TABLE_TOTAL_LABEL = "Total";

const TABLE_TOTAL_SUBTOTAL_FUNCTIONS: Partial<Record<SpreadsheetTableTotalFunction, number>> = {
  average: 101,
  count: 103,
  countNums: 102,
  max: 104,
  min: 105,
  stdDev: 107,
  sum: 109,
  var: 110,
};

function formatA1Cell(row: number, col: number): string {
  return `${colToLetter(col)}${row + 1}`;
}

function formatA1Range(bounds: RectBounds): string {
  const start = formatA1Cell(bounds.topLeft.row, bounds.topLeft.col);
  const end = formatA1Cell(bounds.bottomRight.row, bounds.bottomRight.col);
  return start === end ? start : `${start}:${end}`;
}

function parseCellCoordKey(key: string): CellCoord | null {
  const [rowPart, colPart] = key.split(",");
  const row = Number(rowPart);
  const col = Number(colPart);
  return Number.isInteger(row) && Number.isInteger(col) ? { row, col } : null;
}

function boundsContainCoord(bounds: RectBounds, coord: CellCoord): boolean {
  return (
    coord.row >= bounds.topLeft.row
    && coord.row <= bounds.bottomRight.row
    && coord.col >= bounds.topLeft.col
    && coord.col <= bounds.bottomRight.col
  );
}

function formatStructuredReferenceColumn(columnName: string): string | null {
  const trimmed = columnName.trim();
  const reservedSpecifier = trimmed.replace(/\s+/g, "").toUpperCase();
  if (
    trimmed === ""
    || trimmed.includes("]")
    || reservedSpecifier === "#ALL"
    || reservedSpecifier === "#DATA"
    || reservedSpecifier === "#HEADERS"
    || reservedSpecifier === "#TOTALS"
    || reservedSpecifier === "#THISROW"
    || trimmed.startsWith("@")
  ) {
    return null;
  }

  return `[${trimmed}]`;
}

function cloneTableColumnTotal(
  total: SpreadsheetTableColumn["total"],
): SpreadsheetTableColumn["total"] {
  return total
    ? {
        function: total.function,
        ...(total.customFormula ? { customFormula: total.customFormula } : {}),
      }
    : undefined;
}

function cloneCalculatedFormulaOverrides(
  overrides: SpreadsheetTableColumn["calculatedFormulaOverrides"],
): SpreadsheetTableColumn["calculatedFormulaOverrides"] {
  return overrides && Object.keys(overrides).length > 0
    ? { ...overrides }
    : undefined;
}

function withCalculatedFormulaOverrides(
  overrides: SpreadsheetTableColumn["calculatedFormulaOverrides"],
): Partial<Pick<SpreadsheetTableColumn, "calculatedFormulaOverrides">> {
  const cloned = cloneCalculatedFormulaOverrides(overrides);
  return cloned ? { calculatedFormulaOverrides: cloned } : {};
}

function intersectBounds(a: RectBounds, b: RectBounds): RectBounds | null {
  const top = Math.max(a.topLeft.row, b.topLeft.row);
  const left = Math.max(a.topLeft.col, b.topLeft.col);
  const bottom = Math.min(a.bottomRight.row, b.bottomRight.row);
  const right = Math.min(a.bottomRight.col, b.bottomRight.col);

  if (top > bottom || left > right) return null;
  return {
    topLeft: { row: top, col: left },
    bottomRight: { row: bottom, col: right },
  };
}

function subtractBounds(source: RectBounds, cut: RectBounds): RectBounds[] {
  const intersection = intersectBounds(source, cut);
  if (!intersection) return [source];

  const pieces: RectBounds[] = [];
  if (source.topLeft.row < intersection.topLeft.row) {
    pieces.push({
      topLeft: { ...source.topLeft },
      bottomRight: { row: intersection.topLeft.row - 1, col: source.bottomRight.col },
    });
  }

  if (intersection.bottomRight.row < source.bottomRight.row) {
    pieces.push({
      topLeft: { row: intersection.bottomRight.row + 1, col: source.topLeft.col },
      bottomRight: { ...source.bottomRight },
    });
  }

  if (source.topLeft.col < intersection.topLeft.col) {
    pieces.push({
      topLeft: { row: intersection.topLeft.row, col: source.topLeft.col },
      bottomRight: { row: intersection.bottomRight.row, col: intersection.topLeft.col - 1 },
    });
  }

  if (intersection.bottomRight.col < source.bottomRight.col) {
    pieces.push({
      topLeft: { row: intersection.topLeft.row, col: intersection.bottomRight.col + 1 },
      bottomRight: { row: intersection.bottomRight.row, col: source.bottomRight.col },
    });
  }

  return pieces;
}

function subtractConditionalFormatRange(
  range: CellRange,
  clearBounds: RectBounds[],
): CellRange[] {
  let pieces = [normalizeBounds(range)];
  for (const bounds of clearBounds) {
    pieces = pieces.flatMap((piece) => subtractBounds(piece, bounds));
    if (pieces.length === 0) break;
  }

  return pieces.map((piece) => boundsToCellRange(piece, range.sheet));
}

export interface CellFormatPatch {
  coord: CellCoord;
  format: Partial<CellFormat>;
}

export interface BorderEdgePatch {
  key: string;
  style: BorderStyle | null;
  owner?: BorderEdgeOwner;
  order?: number;
}

export interface CreateChartSheetObjectOptions {
  anchor: SheetObjectAnchorInput;
  chart?: ChartSheetObjectSpec;
  name?: string;
  title?: string;
}

/**
 * Headless spreadsheet document engine responsible for storing sheets,
 * recalculating formulas, and persisting document snapshots.
 */
export class SpreadsheetEngine {
  private state: SpreadsheetDocumentState;
  private persistence: PersistenceAdapter | null;
  private listeners: Set<Listener> = new Set();
  private sheetCounter = 0;
  private tableCounter = 0;
  private pivotTableCounter = 0;
  private pivotResultStates = new Map<PivotTableId, PivotTableResultState>();
  private readonly numericBackend: NumericBackend;
  private locale: string | undefined;
  private functionLanguage: FormulaLanguageSetting;
  private dateOrderPreference: DateOrderPreference;
  private decimalSeparator: string;
  private thousandsSeparator: string;
  private currencySymbol: string;
  private customColors: string[] = [];
  private readonly hasConfiguredLocale: boolean;
  private readonly hasConfiguredFunctionLanguage: boolean;
  private readonly hasConfiguredDateOrderPreference: boolean;
  private readonly hasConfiguredDecimalSeparator: boolean;
  private readonly hasConfiguredThousandsSeparator: boolean;
  private readonly hasConfiguredCurrencySymbol: boolean;
  private readonly includeDefaultFormulaFunctionPacks: boolean;
  private formulaFunctionPacks: readonly FormulaFunctionPack[];
  private formulaFunctionRegistry: FormulaFunctionRegistry;
  private formulaRecalcPlan: FormulaRecalcPlan = createEmptyFormulaRecalcPlan();
  private nextBorderWriteOrder = 1;
  private conditionalFormatCounter = 0;
  private sheetObjectCounter = 0;

  /**
   * Creates a new engine with optional persistence and grid sizing settings.
   */
  constructor(options: EngineOptions = {}) {
    this.persistence = options.persistence ?? null;
    this.numericBackend = options.numericBackend ?? numberBackend;
    this.locale = options.locale;
    this.functionLanguage = normalizeFunctionLanguageSetting(options.functionLanguage);
    this.hasConfiguredLocale = options.locale !== undefined;
    this.hasConfiguredFunctionLanguage = options.functionLanguage !== undefined;
    this.dateOrderPreference = options.dateOrderPreference ?? "browser";
    this.decimalSeparator = normalizeSeparatorSetting(options.decimalSeparator);
    this.thousandsSeparator = normalizeSeparatorSetting(options.thousandsSeparator);
    this.currencySymbol = normalizeCurrencySetting(options.currencySymbol);
    this.includeDefaultFormulaFunctionPacks =
      options.includeDefaultFormulaFunctionPacks
      ?? options.includeBuiltinFormulaFunctionPacks
      ?? true;
    this.formulaFunctionPacks = options.formulaFunctionPacks ?? [];
    this.formulaFunctionRegistry = this.createFormulaFunctionRegistry(this.formulaFunctionPacks);
    this.hasConfiguredDateOrderPreference = options.dateOrderPreference !== undefined;
    this.hasConfiguredDecimalSeparator = options.decimalSeparator !== undefined;
    this.hasConfiguredThousandsSeparator = options.thousandsSeparator !== undefined;
    this.hasConfiguredCurrencySymbol = options.currencySymbol !== undefined;
    const initial = this.initState();
    const rows = normalizeGridDimension(
      initial.config?.rows ?? options.rows,
      DEFAULT_ROWS,
    );
    const cols = normalizeGridDimension(
      initial.config?.cols ?? options.cols,
      DEFAULT_COLS,
    );
    this.state = {
      ...initial,
      config: { rows, cols },
    };
    this.syncNextBorderWriteOrder();
    this.syncConditionalFormatCounter();
    this.syncTableCounter();
    this.syncPivotTableCounter();
    this.syncSheetObjectCounter();
    this.rebuildPivotResultStates();
    this.doRecalc();
  }

  /**
   * Registers a listener that fires after document changes are committed.
   */
  subscribe(listener: Listener): () => void {
    this.listeners.add(listener);
    return () => this.listeners.delete(listener);
  }

  /**
   * Returns the current document state.
   */
  getState(): SpreadsheetDocumentState {
    return this.state;
  }

  /**
   * Returns a deep cloned snapshot suitable for history and restoration.
   */
  createDocumentSnapshot(): DocumentSnapshot {
    return cloneDocument(this.state);
  }

  /**
   * Applies a document mutation, optionally recalculates formulas, and notifies listeners.
   */
  private updateDocument(
    action: (document: SpreadsheetDocumentState) => void,
    options: DocumentMutationOptions = {},
  ): void {
    action(this.state);
    if (options.formulaPlan === "rebuild") {
      this.rebuildFormulaPlan(this.state);
    }
    const shouldRecalc = options.recalc ?? true;
    if (shouldRecalc) {
      this.doRecalc(options.dirtyFormulaRoots);
    }
    let filtersChanged = false;
    if (options.reapplyFilters ?? true) {
      filtersChanged = this.reapplyFiltersForDocument(this.state);
    }
    if (filtersChanged) {
      this.doRecalc();
    }
    this.state = {
      ...this.state,
      sheets: { ...this.state.sheets },
      sheetOrder: [...this.state.sheetOrder],
      namedRanges: { ...this.state.namedRanges },
      tables: { ...this.state.tables },
      pivotSources: { ...this.state.pivotSources },
      pivotTables: { ...this.state.pivotTables },
      sheetObjects: { ...this.state.sheetObjects },
      config: { ...this.state.config },
    };
    this.notify();
    this.persistState();
  }

  /**
   * Replaces the current document with a history snapshot and recalculates formulas.
   */
  replaceDocument(snapshot: DocumentSnapshot): void {
    this.state = {
      ...this.state,
      ...cloneDocument(snapshot),
    };
    this.syncNextBorderWriteOrder();
    this.syncConditionalFormatCounter();
    this.syncTableCounter();
    this.syncPivotTableCounter();
    this.syncSheetObjectCounter();
    this.rebuildFormulaPlan(this.state);
    this.doRecalc();
    this.reapplyFiltersForDocument(this.state);
    this.rebuildPivotResultStates();
    this.doRecalc();
    this.notify();
    this.persistState();
  }

  /**
   * Expands the workbook grid to at least the requested size.
   */
  ensureGridSize(rows: number, cols: number): boolean {
    const nextRows = normalizeGridDimension(rows, this.state.config.rows);
    const nextCols = normalizeGridDimension(cols, this.state.config.cols);
    if (
      nextRows <= this.state.config.rows
      && nextCols <= this.state.config.cols
    ) {
      return false;
    }

    this.updateDocument((document) => {
      document.config = {
        rows: Math.max(document.config.rows, nextRows),
        cols: Math.max(document.config.cols, nextCols),
      };
    }, { recalc: false, reapplyFilters: false });

    return true;
  }

  /**
   * Sets the raw input string for a cell, parsing formulas and clearing empty values.
   */
  setCellInput(sheetId: string, row: number, col: number, input: string): CellWriteResult {
    const sheet = this.state.sheets[sheetId];
    const target = this.resolveSheetCoord(sheet, { row, col });
    const rejection = this.rejectProtectedPivotCellWrites([{
      sheetId,
      row: target.row,
      col: target.col,
    }]);
    if (rejection) return rejection;

    const dirtyFormulaRoots: string[] = [];
    this.updateDocument((document) => {
      const sheet = document.sheets[sheetId];
      if (!sheet) return;

      const target = this.resolveSheetCoord(sheet, { row, col });
      const key = cellKey(target.row, target.col);
      dirtyFormulaRoots.push(`${sheetId}!${key}`);
      if (input.trim() === "") {
        delete sheet.cells[key];
        this.syncFormulaPlanCell(document, sheetId, key);
        this.syncTableHeaderForCellEdit(document, sheetId, target);
        this.syncTableCalculatedColumnsForCellEdits(document, [{
          sheetId,
          coord: target,
          kind: "nonFormula",
        }]);
        return;
      }

      const cell: CellData = sheet.cells[key]
        ? { ...sheet.cells[key] }
        : { input: "", value: null };
      delete cell.spill;
      cell.input = input;
      parseInput(
        cell,
        this.numericBackend,
        this.locale,
        this.dateOrderPreference,
        this.decimalSeparator,
        this.thousandsSeparator,
        this.functionLanguage,
        undefined,
        this.formulaFunctionRegistry,
      );
      sheet.cells[key] = cell;
      const editKind = isFormulaInput(cell.input) ? "formula" : "nonFormula";
      this.syncFormulaPlanCell(document, sheetId, key);
      const autoExpandedTableIds = this.syncTableAutoExpansionForCellEdits(document, [{
        sheetId,
        coord: target,
      }]);
      this.syncTableHeaderForCellEdit(document, sheetId, target);
      this.syncTableCalculatedColumnsForCellEdits(document, [{
        sheetId,
        coord: target,
        kind: editKind,
      }]);
      this.applyTableAutoExpansionFollowers(document, autoExpandedTableIds);
      if (autoExpandedTableIds.size > 0) {
        this.rebuildFormulaPlan(document);
      }
    }, { dirtyFormulaRoots });
    return { ok: true };
  }

  /**
   * Builds parsed cell data using this workbook instance's runtime settings.
   */
  private parseCellInput(input: string, options: ParseCellInputOptions = {}): CellData {
    const cell: CellData = {
      input,
      value: null,
    };
    const format = cloneCellFormat(options.format);
    if (format) {
      cell.format = format;
    }
    parseInput(
      cell,
      this.numericBackend,
      this.locale,
      this.dateOrderPreference,
      this.decimalSeparator,
      this.thousandsSeparator,
      this.functionLanguage,
      options.formulaMode,
      this.formulaFunctionRegistry,
    );
    return cell;
  }

  private resolveValuePasteInput(
    displayText: string,
    fallback: CellValueInputFallback | undefined,
  ): string {
    const probe = this.parseCellInput(displayText);
    if (probe.source && probe.source.kind !== "text") {
      return probe.input;
    }

    if (fallback) {
      return buildCommittedCellInput(
        {
          input: displayText,
          value: fallback.value,
          source: fallback.source,
        },
        this.locale,
        this.dateOrderPreference,
        this.decimalSeparator,
        this.functionLanguage,
        this.formulaFunctionRegistry,
      );
    }

    return displayText;
  }

  /**
   * Applies a batch of cell-level writes and recalculates once for the batch.
   */
  writeCells(
    writes: Iterable<CellWrite>,
    options: WriteCellsOptions = {},
  ): CellWriteResult {
    const entries = [...writes];
    if (entries.length === 0) return { ok: true };
    const rejection = this.rejectProtectedPivotCellWrites(entries);
    if (rejection) return rejection;

    const dirtyFormulaRoots = new Set<string>();
    const mutationOptions: DocumentMutationOptions = { ...options };
    if (options.formulaPlan !== "rebuild") {
      mutationOptions.dirtyFormulaRoots = dirtyFormulaRoots;
    }

    this.updateDocument((document) => {
      const headerSyncTargets: Array<{ sheetId: string; coord: CellCoord }> = [];
      const calculatedColumnEdits: TableCalculatedColumnCellEdit[] = [];
      const autoExpansionTargets: TableAutoExpansionCellEdit[] = [];

      for (const write of entries) {
        const sheet = document.sheets[write.sheetId];
        if (!sheet) continue;

        const key = cellKey(write.row, write.col);
        if (write.kind !== "format") {
          dirtyFormulaRoots.add(`${write.sheetId}!${key}`);
        }

        switch (write.kind) {
          case "input":
            sheet.cells[key] = this.parseCellInput(write.input, {
              format: write.format,
              formulaMode: write.formulaMode,
            });
            this.syncFormulaPlanCell(document, write.sheetId, key);
            headerSyncTargets.push({ sheetId: write.sheetId, coord: write });
            autoExpansionTargets.push({ sheetId: write.sheetId, coord: write });
            break;
          case "value-input":
            sheet.cells[key] = this.parseCellInput(
              this.resolveValuePasteInput(write.displayText, write.fallback),
              { format: write.format },
            );
            this.syncFormulaPlanCell(document, write.sheetId, key);
            headerSyncTargets.push({ sheetId: write.sheetId, coord: write });
            autoExpansionTargets.push({ sheetId: write.sheetId, coord: write });
            break;
          case "clear-input": {
            const existing = sheet.cells[key];
            if (!existing) break;

            const format = cloneCellFormat(existing.format);
            if (format) {
              sheet.cells[key] = {
                input: "",
                value: null,
                format,
              };
            } else {
              delete sheet.cells[key];
            }
            this.syncFormulaPlanCell(document, write.sheetId, key);
            headerSyncTargets.push({ sheetId: write.sheetId, coord: write });
            break;
          }
          case "delete":
            delete sheet.cells[key];
            this.syncFormulaPlanCell(document, write.sheetId, key);
            headerSyncTargets.push({ sheetId: write.sheetId, coord: write });
            break;
          case "format": {
            const format = cloneCellFormat(write.format);
            const existing = sheet.cells[key];

            if (format) {
              sheet.cells[key] = existing
                ? { ...existing, format }
                : { input: "", value: null, format };
              break;
            }

            if (!existing) break;
            if (existing.input === "" && existing.value === null) {
              delete sheet.cells[key];
              break;
            }

            const nextCell = { ...existing };
            delete nextCell.format;
            sheet.cells[key] = nextCell;
            break;
          }
        }
      }

      const autoExpandedTableIds = this.syncTableAutoExpansionForCellEdits(
        document,
        autoExpansionTargets,
      );
      const seen = new Set<string>();
      for (const target of headerSyncTargets) {
        const key = `${target.sheetId}!${cellKey(target.coord.row, target.coord.col)}`;
        if (seen.has(key)) continue;
        seen.add(key);
        this.syncTableHeaderForCellEdit(document, target.sheetId, target.coord);
        calculatedColumnEdits.push({
          sheetId: target.sheetId,
          coord: target.coord,
          kind: isFormulaInput(
            document.sheets[target.sheetId]?.cells[cellKey(target.coord.row, target.coord.col)]?.input ?? "",
          )
            ? "formula"
            : "nonFormula",
        });
      }
      this.syncTableCalculatedColumnsForCellEdits(document, calculatedColumnEdits);
      this.applyTableAutoExpansionFollowers(document, autoExpandedTableIds);
      if (autoExpandedTableIds.size > 0) {
        this.rebuildFormulaPlan(document);
      }
    }, mutationOptions);
    return { ok: true };
  }

  /**
   * Clears the input and computed value for each provided cell coordinate.
   */
  clearCells(sheetId: string, coords: Iterable<CellCoord>): CellWriteResult {
    const sheet = this.state.sheets[sheetId];
    const targets = [...coords].map((coord) => this.resolveSheetCoord(sheet, coord));
    const rejection = this.rejectProtectedPivotCellWrites(
      targets.map((coord) => ({ sheetId, row: coord.row, col: coord.col })),
    );
    if (rejection) return rejection;

    const dirtyFormulaRoots: string[] = [];
    this.updateDocument((document) => {
      const sheet = document.sheets[sheetId];
      if (!sheet) return;

      const cleared = new Set<string>();
      const calculatedColumnEdits: TableCalculatedColumnCellEdit[] = [];
      for (const coord of targets) {
        const target = this.resolveSheetCoord(sheet, coord);
        const key = cellKey(target.row, target.col);
        if (cleared.has(key)) continue;
        cleared.add(key);
        dirtyFormulaRoots.push(`${sheetId}!${key}`);
        const cell = sheet.cells[key];
        if (!cell) continue;
        sheet.cells[key] = {
          ...cell,
          input: "",
          value: null,
          source: undefined,
        };
        this.syncFormulaPlanCell(document, sheetId, key);
        this.syncTableHeaderForCellEdit(document, sheetId, target);
        calculatedColumnEdits.push({
          sheetId,
          coord: target,
          kind: "nonFormula",
        });
      }
      this.syncTableCalculatedColumnsForCellEdits(document, calculatedColumnEdits);
    }, { dirtyFormulaRoots });
    return { ok: true };
  }

  /**
   * Merges formatting properties into the provided cells without recalculating formulas.
   */
  formatCells(
    sheetId: string,
    coords: Iterable<CellCoord>,
    format: Partial<CellFormat>,
  ): CellWriteResult {
    const sheet = this.state.sheets[sheetId];
    const targets = [...coords].map((coord) => this.resolveSheetCoord(sheet, coord));
    const rejection = this.rejectProtectedPivotCellWrites(
      targets.map((coord) => ({ sheetId, row: coord.row, col: coord.col })),
    );
    if (rejection) return rejection;

    this.updateDocument((document) => {
      const sheet = document.sheets[sheetId];
      if (!sheet) return;

      const formatted = new Set<string>();
      for (const coord of targets) {
        const target = this.resolveSheetCoord(sheet, coord);
        const key = cellKey(target.row, target.col);
        if (formatted.has(key)) continue;
        formatted.add(key);
        if (!sheet.cells[key]) {
          sheet.cells[key] = { input: "", value: null };
        }
        sheet.cells[key].format = mergeCellFormats(sheet.cells[key].format, format);
      }
    }, { recalc: false });
    return { ok: true };
  }

  /**
   * Applies per-cell formatting patches without recalculating formulas.
   */
  formatCellPatches(
    sheetId: string,
    patches: Iterable<CellFormatPatch>,
  ): CellWriteResult {
    const entries = [...patches];
    const sheet = this.state.sheets[sheetId];
    const rejection = this.rejectProtectedPivotCellWrites(
      entries.map((patch) => {
        const target = this.resolveSheetCoord(sheet, patch.coord);
        return { sheetId, row: target.row, col: target.col };
      }),
    );
    if (rejection) return rejection;

    this.updateDocument((document) => {
      const sheet = document.sheets[sheetId];
      if (!sheet) return;

      const mergedPatches = new Map<string, Partial<CellFormat>>();
      for (const patch of entries) {
        const target = this.resolveSheetCoord(sheet, patch.coord);
        const key = cellKey(target.row, target.col);
        mergedPatches.set(key, {
          ...mergedPatches.get(key),
          ...patch.format,
        });
      }

      for (const [key, format] of mergedPatches) {
        if (!sheet.cells[key]) {
          sheet.cells[key] = { input: "", value: null };
        }
        sheet.cells[key].format = mergeCellFormats(sheet.cells[key].format, format);
      }
    }, { recalc: false });
    return { ok: true };
  }

  /**
   * Adds a worksheet-level conditional format rule without recalculating formulas.
   */
  addConditionalFormatRule(
    sheetId: string,
    input: Omit<ConditionalFormatRuleInput, "id"> & { id?: string },
  ): string | null {
    if (!this.state.sheets[sheetId]) return null;

    const id = input.id?.trim() || this.nextConditionalFormatRuleId();
    const rule = this.normalizeConditionalFormatRule({
      ...input,
      id,
      priority: 0,
    }, 0, { functionRegistry: this.formulaFunctionRegistry });
    if (!rule) return null;

    this.updateDocument((document) => {
      const sheet = document.sheets[sheetId];
      if (!sheet) return;

      const existingRules = this.normalizeConditionalFormatRules(
        sheet.conditionalFormats,
        { functionRegistry: this.formulaFunctionRegistry },
      )
        .map((existing) => ({
          ...existing,
          priority: existing.priority + 1,
        }));
      sheet.conditionalFormats = this.normalizeConditionalFormatRules(
        [rule, ...existingRules],
        { functionRegistry: this.formulaFunctionRegistry },
      );
    }, { recalc: false });

    return id;
  }

  /**
   * Replaces a worksheet-level conditional format rule while preserving its priority.
   */
  updateConditionalFormatRule(
    sheetId: string,
    ruleId: string,
    input: Omit<ConditionalFormatRuleInput, "id" | "priority">,
  ): boolean {
    const sheet = this.state.sheets[sheetId];
    if (!sheet) return false;

    const existingRules = this.normalizeConditionalFormatRules(
      sheet.conditionalFormats,
      { functionRegistry: this.formulaFunctionRegistry },
    );
    const existingRule = existingRules.find((rule) => rule.id === ruleId);
    if (!existingRule) return false;

    const nextRule = this.normalizeConditionalFormatRule({
      ...input,
      id: ruleId,
      priority: existingRule.priority,
    }, existingRule.priority, { functionRegistry: this.formulaFunctionRegistry });
    if (!nextRule) return false;

    this.updateDocument((document) => {
      const targetSheet = document.sheets[sheetId];
      if (!targetSheet) return;

      const rules = this.normalizeConditionalFormatRules(
        targetSheet.conditionalFormats,
        { functionRegistry: this.formulaFunctionRegistry },
      );
      const index = rules.findIndex((rule) => rule.id === ruleId);
      if (index < 0) return;

      rules[index] = nextRule;
      targetSheet.conditionalFormats = this.normalizeConditionalFormatRules(
        rules,
        { functionRegistry: this.formulaFunctionRegistry },
      );
    }, { recalc: false });

    return true;
  }

  /**
   * Deletes a worksheet-level conditional format rule.
   */
  deleteConditionalFormatRule(sheetId: string, ruleId: string): boolean {
    const sheet = this.state.sheets[sheetId];
    if (!sheet) return false;

    const existingRules = this.normalizeConditionalFormatRules(
      sheet.conditionalFormats,
      { functionRegistry: this.formulaFunctionRegistry },
    );
    if (!existingRules.some((rule) => rule.id === ruleId)) return false;

    this.updateDocument((document) => {
      const targetSheet = document.sheets[sheetId];
      if (!targetSheet) return;

      const rules = this.normalizeConditionalFormatRules(
        targetSheet.conditionalFormats,
        { functionRegistry: this.formulaFunctionRegistry },
      )
        .filter((rule) => rule.id !== ruleId);
      if (rules.length > 0) {
        targetSheet.conditionalFormats = this.normalizeConditionalFormatRules(
          rules,
          { functionRegistry: this.formulaFunctionRegistry },
        );
      } else {
        delete targetSheet.conditionalFormats;
      }
    }, { recalc: false });

    return true;
  }

  /**
   * Deletes every conditional format rule on a worksheet.
   */
  clearConditionalFormatRules(sheetId: string): boolean {
    const sheet = this.state.sheets[sheetId];
    if (!sheet) return false;

    const existingRules = this.normalizeConditionalFormatRules(
      sheet.conditionalFormats,
      { functionRegistry: this.formulaFunctionRegistry },
    );
    if (existingRules.length === 0) return false;

    this.updateDocument((document) => {
      const targetSheet = document.sheets[sheetId];
      if (!targetSheet) return;
      delete targetSheet.conditionalFormats;
    }, { recalc: false });

    return true;
  }

  /**
   * Clears conditional format coverage from the supplied ranges.
   *
   * Rules that lose every apply range are removed. Rules with partial overlap
   * keep the remaining rectangular fragments in priority order.
   */
  clearConditionalFormatRulesInRanges(
    sheetId: string,
    ranges: SelectionRange[],
  ): boolean {
    const sheet = this.state.sheets[sheetId];
    if (!sheet || ranges.length === 0) return false;

    const existingRules = this.normalizeConditionalFormatRules(
      sheet.conditionalFormats,
      { functionRegistry: this.formulaFunctionRegistry },
    );
    if (existingRules.length === 0) return false;

    const clearBounds = ranges.map((range) => normalizeBounds(range));
    const hasOverlap = existingRules.some((rule) => (
      rule.ranges.some((range) => (
        clearBounds.some((bounds) => intersectBounds(normalizeBounds(range), bounds) !== null)
      ))
    ));
    if (!hasOverlap) return false;

    this.updateDocument((document) => {
      const targetSheet = document.sheets[sheetId];
      if (!targetSheet) return;

      const nextRules = this.normalizeConditionalFormatRules(
        targetSheet.conditionalFormats,
        { functionRegistry: this.formulaFunctionRegistry },
      )
        .map((rule) => ({
          ...rule,
          ranges: rule.ranges.flatMap((range) => subtractConditionalFormatRange(range, clearBounds)),
        }))
        .filter((rule) => rule.ranges.length > 0);

      if (nextRules.length > 0) {
        targetSheet.conditionalFormats = this.normalizeConditionalFormatRules(
          nextRules,
          { functionRegistry: this.formulaFunctionRegistry },
        );
      } else {
        delete targetSheet.conditionalFormats;
      }
    }, { recalc: false });

    return true;
  }

  /**
   * Moves a worksheet-level conditional format rule in priority order.
   */
  moveConditionalFormatRule(
    sheetId: string,
    ruleId: string,
    direction: "up" | "down",
  ): boolean {
    const sheet = this.state.sheets[sheetId];
    if (!sheet) return false;

    const existingRules = this.normalizeConditionalFormatRules(
      sheet.conditionalFormats,
      { functionRegistry: this.formulaFunctionRegistry },
    );
    const currentIndex = existingRules.findIndex((rule) => rule.id === ruleId);
    if (currentIndex < 0) return false;

    const nextIndex = direction === "up" ? currentIndex - 1 : currentIndex + 1;
    if (nextIndex < 0 || nextIndex >= existingRules.length) return false;

    this.updateDocument((document) => {
      const targetSheet = document.sheets[sheetId];
      if (!targetSheet) return;

      const rules = this.normalizeConditionalFormatRules(
        targetSheet.conditionalFormats,
        { functionRegistry: this.formulaFunctionRegistry },
      );
      const index = rules.findIndex((rule) => rule.id === ruleId);
      const swapIndex = direction === "up" ? index - 1 : index + 1;
      if (index < 0 || swapIndex < 0 || swapIndex >= rules.length) return;

      const [rule] = rules.splice(index, 1);
      rules.splice(swapIndex, 0, rule);
      targetSheet.conditionalFormats = this.normalizeConditionalFormatRules(
        rules.map((existing, priority) => ({ ...existing, priority })),
        { functionRegistry: this.formulaFunctionRegistry },
      );
    }, { recalc: false });

    return true;
  }

  /**
   * Duplicates a worksheet-level conditional format rule directly below the source rule.
   */
  duplicateConditionalFormatRule(sheetId: string, ruleId: string): string | null {
    const sheet = this.state.sheets[sheetId];
    if (!sheet) return null;

    const existingRules = this.normalizeConditionalFormatRules(
      sheet.conditionalFormats,
      { functionRegistry: this.formulaFunctionRegistry },
    );
    const existingIndex = existingRules.findIndex((rule) => rule.id === ruleId);
    if (existingIndex < 0) return null;

    const id = this.nextConditionalFormatRuleId();
    let duplicated = false;
    this.updateDocument((document) => {
      const targetSheet = document.sheets[sheetId];
      if (!targetSheet) return;

      const rules = this.normalizeConditionalFormatRules(
        targetSheet.conditionalFormats,
        { functionRegistry: this.formulaFunctionRegistry },
      );
      const index = rules.findIndex((rule) => rule.id === ruleId);
      if (index < 0) return;

      const sourceRule = rules[index];
      const duplicateRule = this.normalizeConditionalFormatRule({
        ...sourceRule,
        id,
        priority: index + 1,
      }, index + 1, { functionRegistry: this.formulaFunctionRegistry });
      if (!duplicateRule) return;

      rules.splice(index + 1, 0, duplicateRule);
      targetSheet.conditionalFormats = this.normalizeConditionalFormatRules(
        rules.map((rule, priority) => ({ ...rule, priority })),
        { functionRegistry: this.formulaFunctionRegistry },
      );
      duplicated = true;
    }, { recalc: false });

    return duplicated ? id : null;
  }

  /**
   * Applies border edge patches without recalculating formulas.
   */
  patchBorderEdges(
    sheetId: string,
    patches: Iterable<BorderEdgePatch>,
  ): CellWriteResult {
    const entries = [...patches];
    const targets = entries.flatMap((patch) => {
      const edge = parseBorderEdgeKey(patch.key);
      if (!edge) return [];
      const owners: BorderEdgeOwner[] = patch.owner
        ? [patch.owner]
        : ["start", "end"];
      return owners.flatMap((owner) => {
        const coord = getOwnerCellForBorderEdge(edge, owner);
        return coord
          ? [{ sheetId, row: coord.row, col: coord.col }]
          : [];
      });
    });
    const rejection = this.rejectProtectedPivotCellWrites(targets);
    if (rejection) return rejection;

    this.updateDocument((document) => {
      const sheet = document.sheets[sheetId];
      if (!sheet) return;

      const mergedPatches = new Map<string, BorderEdgePatch>();
      for (const patch of entries) {
        mergedPatches.set(`${patch.key}:${patch.owner ?? "both"}`, {
          ...patch,
          style: patch.style ? createBorderStyle(patch.style) : null,
        });
      }

      for (const patch of mergedPatches.values()) {
        const owners: BorderEdgeOwner[] = patch.owner ? [patch.owner] : ["start", "end"];
        let nextEdge = normalizeBorderEdge(sheet.borderEdges[patch.key]);

        for (const owner of owners) {
          const order = patch.style
            ? (patch.order ?? this.nextBorderWriteOrder++)
            : 0;
          nextEdge = withBorderEdgeContribution(
            nextEdge,
            owner,
            patch.style,
            order,
          ) ?? {};
        }

        if (nextEdge.start || nextEdge.end) {
          sheet.borderEdges[patch.key] = nextEdge;
        } else {
          delete sheet.borderEdges[patch.key];
        }
      }
    }, { recalc: false });
    return { ok: true };
  }

  getSheetObject(objectId: string): SheetObject | undefined {
    const object = this.state.sheetObjects[objectId];
    return object ? cloneSheetObject(object) : undefined;
  }

  getSheetObjects(sheetId?: string): SheetObject[] {
    return Object.values(this.state.sheetObjects)
      .filter((object) => sheetId === undefined || object.sheetId === sheetId)
      .sort((a, b) => a.zIndex - b.zIndex || a.id.localeCompare(b.id))
      .map((object) => cloneSheetObject(object));
  }

  createChartSheetObject(
    sheetId: string,
    options: CreateChartSheetObjectOptions,
  ): SheetObject | null {
    if (!this.state.sheets[sheetId]) return null;

    const anchor = normalizeSheetObjectAnchor(options.anchor);
    if (!anchor) return null;

    const id = this.nextSheetObjectId();
    const chart = normalizeChartSpec({
      ...(options.chart ?? {}),
      ...(options.title?.trim() ? { title: options.title.trim() } : {}),
    });
    const object: SheetObject = {
      id,
      kind: "chart",
      name: options.name?.trim() || `Chart ${this.sheetObjectCounter}`,
      sheetId,
      anchor,
      zIndex: this.getNextSheetObjectZIndex(sheetId),
      chart,
    };

    this.updateDocument((document) => {
      if (!document.sheets[sheetId]) return;
      document.sheetObjects[id] = cloneSheetObject(object);
    }, { recalc: false, reapplyFilters: false });

    return cloneSheetObject(object);
  }

  updateChartSpec(objectId: string, spec: ChartSheetObjectSpec): SheetObject | null {
    let updated: SheetObject | null = null;
    this.updateDocument((document) => {
      const object = document.sheetObjects[objectId];
      if (!object || object.kind !== "chart") return;

      updated = {
        ...object,
        chart: normalizeChartSpec({
          ...(object.chart ?? {}),
          ...spec,
        }),
      };
      document.sheetObjects[objectId] = cloneSheetObject(updated);
    }, { recalc: false, reapplyFilters: false });

    return updated ? cloneSheetObject(updated) : null;
  }

  updateChartSource(objectId: string, source: ChartDataSource | undefined): SheetObject | null {
    return this.updateChartSpec(objectId, {
      source: cloneChartDataSource(source),
    });
  }

  getResolvedChartData(objectId: string): ResolvedChartData | null {
    const object = this.state.sheetObjects[objectId];
    if (!object || object.kind !== "chart") return null;
    const chart = normalizeChartSpec(object.chart);
    const source = normalizeChartDataSource(chart.source);
    if (!source) return null;

    let data: ResolvedChartData | null = null;
    switch (source.kind) {
      case "range":
        data = this.resolveRangeChartData(source, chart.dataOptions);
        break;
      case "table":
        data = this.resolveTableChartData(source, chart.dataOptions);
        break;
      case "namedRange":
        data = this.resolveNamedRangeChartData(source, chart.dataOptions);
        break;
    }
    return data ? this.applyChartConfiguration(data, chart) : null;
  }

  updateSheetObjectAnchor(
    objectId: string,
    anchor: SheetObjectAnchor | SheetObjectAnchorInput,
  ): SheetObject | null {
    const normalizedAnchor = normalizeSheetObjectAnchor(anchor);
    if (!normalizedAnchor) return null;

    let updated: SheetObject | null = null;
    this.updateDocument((document) => {
      const object = document.sheetObjects[objectId];
      if (!object || !document.sheets[object.sheetId]) return;

      updated = {
        ...object,
        anchor: normalizedAnchor,
      };
      document.sheetObjects[objectId] = cloneSheetObject(updated);
    }, { recalc: false, reapplyFilters: false });

    return updated ? cloneSheetObject(updated) : null;
  }

  updateSheetObjectZIndex(objectId: string, zIndex: number): SheetObject | null {
    if (!Number.isFinite(zIndex)) return null;

    let updated: SheetObject | null = null;
    this.updateDocument((document) => {
      const object = document.sheetObjects[objectId];
      if (!object) return;

      updated = {
        ...object,
        zIndex: Math.max(0, Math.floor(zIndex)),
      };
      document.sheetObjects[objectId] = cloneSheetObject(updated);
    }, { recalc: false, reapplyFilters: false });

    return updated ? cloneSheetObject(updated) : null;
  }

  duplicateSheetObject(objectId: string): SheetObject | null {
    const source = this.state.sheetObjects[objectId];
    if (!source || !this.state.sheets[source.sheetId]) return null;

    const id = this.nextSheetObjectId();
    const duplicate: SheetObject = {
      ...cloneSheetObject(source),
      id,
      name: `${source.name} Copy`,
      anchor: {
        ...source.anchor,
        offsetX: source.anchor.offsetX + 24,
        offsetY: source.anchor.offsetY + 24,
      },
      zIndex: this.getNextSheetObjectZIndex(source.sheetId),
    };

    this.updateDocument((document) => {
      if (!document.sheets[source.sheetId]) return;
      document.sheetObjects[id] = cloneSheetObject(duplicate);
    }, { recalc: false, reapplyFilters: false });

    return cloneSheetObject(duplicate);
  }

  removeSheetObject(objectId: string): boolean {
    if (!this.state.sheetObjects[objectId]) return false;

    this.updateDocument((document) => {
      delete document.sheetObjects[objectId];
    }, { recalc: false, reapplyFilters: false });

    return true;
  }

  /**
   * Adds a new sheet to the document and returns its generated id.
   */
  addSheet(): string {
    const id = this.nextSheetId();
    const name = `Sheet${this.state.sheetOrder.length + 1}`;
    const sheet = this.createSheet(id, name);

    this.updateDocument((document) => {
      document.sheets[id] = sheet;
      document.sheetOrder.push(id);
      this.rebuildFormulaPlan(document);
    });

    return id;
  }

  /**
   * Removes a sheet when at least one sheet remains in the document.
   */
  removeSheet(sheetId: string): boolean {
    if (this.state.sheetOrder.length <= 1) return false;
    if (!this.state.sheets[sheetId]) return false;

    const removedTableIds = new Set(
      Object.values(this.state.tables)
        .filter((table) => table.sheetId === sheetId)
        .map((table) => table.id),
    );
    const removedPivotTableIds = new Set(
      Object.values(this.state.pivotTables)
        .filter((pivotTable) => pivotTable.sheetId === sheetId)
        .map((pivotTable) => pivotTable.id),
    );
    const removedPivotSourceIds = new Set(
      Object.values(this.state.pivotSources)
        .filter((source) => (
          source.kind === "range"
            ? source.sheetId === sheetId
            : removedTableIds.has(source.tableId)
        ))
        .map((source) => source.id),
    );
    if (
      Object.values(this.state.pivotTables).some((pivotTable) => (
        !removedPivotTableIds.has(pivotTable.id)
        && removedPivotSourceIds.has(pivotTable.sourceId)
      ))
    ) {
      return false;
    }

    this.updateDocument((document) => {
      const removedNamedRangeNames = new Set(
        Object.values(document.namedRanges)
          .filter((namedRange) => namedRange.sheetId === sheetId)
          .map((namedRange) => normalizeNamedRangeKey(namedRange.name)),
      );
      delete document.sheets[sheetId];
      document.sheetOrder = document.sheetOrder.filter((id) => id !== sheetId);
      document.tables = Object.fromEntries(
        Object.entries(document.tables).filter(([, table]) => table.sheetId !== sheetId),
      );
      document.pivotSources = Object.fromEntries(
        Object.entries(document.pivotSources)
          .filter(([sourceId]) => !removedPivotSourceIds.has(sourceId)),
      );
      document.pivotTables = Object.fromEntries(
        Object.entries(document.pivotTables)
          .filter(([pivotTableId]) => !removedPivotTableIds.has(pivotTableId)),
      );
      for (const pivotTableId of removedPivotTableIds) {
        this.pivotResultStates.delete(pivotTableId);
      }
      document.sheetObjects = Object.fromEntries(
        Object.entries(document.sheetObjects)
          .filter(([, object]) => object.sheetId !== sheetId)
          .map(([objectId, object]) => {
            const nextObject = cloneSheetObject(object);
            if (
              nextObject.kind === "chart"
            ) {
              const series = nextObject.chart?.series
                ?.flatMap((item) => (
                  item.valuesSource?.sheetId === sheetId
                    ? []
                    : [{
                        ...item,
                        ...(item.bubbleSizeSource?.sheetId === sheetId
                          ? { bubbleSizeSource: undefined }
                          : {}),
                        ...(item.nameSource?.sheetId === sheetId
                          ? { nameSource: undefined }
                          : {}),
                        ...(item.xValuesSource?.sheetId === sheetId
                          ? { xValuesSource: undefined }
                          : {}),
                      }]
                ));
              const axes = nextObject.chart?.axes
                ? Object.fromEntries(
                    Object.entries(nextObject.chart.axes).map(([key, axis]) => [
                      key,
                      axis?.title?.source?.sheetId === sheetId
                        ? {
                            ...axis,
                            title: {
                              ...axis.title,
                              source: undefined,
                            },
                          }
                        : axis,
                    ]),
                  ) as ChartSheetObjectSpec["axes"]
                : undefined;
              const source = nextObject.chart?.source;
              const sourceWasRemoved = source?.kind === "range"
                ? source.sheetId === sheetId
                : source?.kind === "table"
                  ? removedTableIds.has(source.tableId)
                  : source?.kind === "namedRange"
                    ? removedNamedRangeNames.has(normalizeNamedRangeKey(source.name))
                    : false;
              nextObject.chart = {
                ...nextObject.chart,
                ...(axes ? { axes } : {}),
                ...(nextObject.chart?.categorySource?.sheetId === sheetId
                  ? { categorySource: undefined }
                  : {}),
                ...(sourceWasRemoved
                  ? { source: undefined }
                  : {}),
                ...(nextObject.chart?.titleOptions?.source?.sheetId === sheetId
                  ? {
                      titleOptions: {
                        ...nextObject.chart.titleOptions,
                        source: undefined,
                      },
                    }
                  : {}),
                ...(series ? { series } : {}),
              };
            }
            return [objectId, nextObject];
          }),
      );
      this.rebuildFormulaPlan(document);
    });

    return true;
  }

  /**
   * Renames a sheet and rewrites sheet-qualified formula references across the document.
   */
  renameSheet(sheetId: string, name: string): boolean {
    const sheet = this.state.sheets[sheetId];
    if (!sheet) return false;

    const nextName = name.trim();
    if (!nextName || nextName === sheet.name) return false;
    if (
      Object.values(this.state.sheets).some(
        (other) => other.id !== sheetId && other.name === nextName,
      )
    ) {
      return false;
    }

    this.updateDocument((document) => {
      const targetSheet = document.sheets[sheetId];
      if (!targetSheet) return;

      const previousName = targetSheet.name;
      targetSheet.name = nextName;

      for (const worksheet of Object.values(document.sheets)) {
        for (const cell of Object.values(worksheet.cells)) {
          const nextInput = renameSheetRefsInFormula(
            cell.input,
            previousName,
            nextName,
          );
          if (nextInput !== cell.input) {
            cell.input = nextInput;
            parseInput(
              cell,
              this.numericBackend,
              this.locale,
              this.dateOrderPreference,
              this.decimalSeparator,
              this.thousandsSeparator,
              this.functionLanguage,
              "canonical",
              this.formulaFunctionRegistry,
            );
          }
        }
      }

      this.rebuildFormulaPlan(document);
    });

    return true;
  }

  defineNamedRange(name: string, input: NamedRangeInput): boolean {
    if (!isValidNamedRangeName(name)) return false;

    const sheet = this.state.sheets[input.sheetId];
    if (!sheet) return false;

    const key = normalizeNamedRangeKey(name);
    const start = this.resolveSheetCoord(sheet, input.start);
    const end = this.resolveSheetCoord(sheet, input.end ?? input.start);
    const normalized = createNamedRange(name, {
      sheetId: input.sheetId,
      start,
      end,
    });
    const previous = this.state.namedRanges[key];
    if (
      previous
      && previous.name === normalized.name
      && previous.sheetId === normalized.sheetId
      && previous.start.row === normalized.start.row
      && previous.start.col === normalized.start.col
      && previous.end.row === normalized.end.row
      && previous.end.col === normalized.end.col
    ) {
      return false;
    }

    this.updateDocument((document) => {
      document.namedRanges[key] = normalized;
    }, { formulaPlan: "rebuild" });

    return true;
  }

  removeNamedRange(name: string): boolean {
    const key = normalizeNamedRangeKey(name);
    if (!this.state.namedRanges[key]) return false;

    this.updateDocument((document) => {
      delete document.namedRanges[key];
    }, { formulaPlan: "rebuild" });

    return true;
  }

  createTable(input: SpreadsheetTableInput): SpreadsheetTable | null {
    const sheet = this.state.sheets[input.sheetId];
    if (!sheet) return null;

    const bounds = this.normalizeTableBounds(input.start, input.end ?? input.start);
    if (!bounds) return null;
    if (this.hasPivotGeneratedRegionIntersection(input.sheetId, bounds)) {
      return null;
    }

    const name = input.name?.trim() || this.nextDefaultTableName();
    if (!this.isTableNameAvailable(name)) return null;

    const range = boundsToCellRange(bounds);
    const probe = {
      sheetId: input.sheetId,
      range,
    };
    if (
      Object.values(this.state.tables).some((table) =>
        doSpreadsheetTableRangesOverlap(table, probe)
      )
    ) {
      return null;
    }

    const hasHeaders = input.hasHeaders ?? true;
    const columnNames = this.getTableColumnNames(sheet, bounds, hasHeaders);
    const table: SpreadsheetTable = {
      id: this.nextTableId(),
      name,
      sheetId: input.sheetId,
      range,
      hasHeaders,
      style: normalizeSpreadsheetTableStyleOptions(undefined),
      columns: createSpreadsheetTableColumns(columnNames),
    };

    this.updateDocument((document) => {
      document.tables[table.id] = table;
    }, { formulaPlan: "rebuild", reapplyFilters: false });

    return this.cloneTable(table);
  }

  createTableFromRange(
    sheetId: string,
    bounds: RectBounds,
    options: CreateSpreadsheetTableOptions = {},
  ): SpreadsheetTable | null {
    return this.createTable({
      sheetId,
      start: bounds.topLeft,
      end: bounds.bottomRight,
      name: options.name,
      hasHeaders: options.hasHeaders,
    });
  }

  resizeTable(tableIdOrName: string, bounds: RectBounds): SpreadsheetTable | null {
    const table = this.resolveTable(tableIdOrName);
    if (!table) return null;

    const sheet = this.state.sheets[table.sheetId];
    if (!sheet) return null;

    const nextBounds = this.normalizeTableBounds(bounds.topLeft, bounds.bottomRight);
    if (!nextBounds) return null;

    const currentBounds = normalizeSpreadsheetTableBounds(table.range.start, table.range.end);
    if (areBoundsEqual(currentBounds, nextBounds)) return null;
    if (this.hasPivotGeneratedRegionIntersection(table.sheetId, nextBounds)) {
      return null;
    }

    const range = boundsToCellRange(nextBounds);
    const probe = {
      sheetId: table.sheetId,
      range,
    };
    if (
      Object.values(this.state.tables).some((candidate) =>
        candidate.id !== table.id
        && doSpreadsheetTableRangesOverlap(candidate, probe)
      )
    ) {
      return null;
    }

    const columns = this.getResizedTableColumns(sheet, table, nextBounds);
    const resizedProbe: SpreadsheetTable = {
      ...table,
      range,
      columns,
    };
    const filterBounds = getSpreadsheetTableFilterBounds(resizedProbe);
    const filter = this.getResizedTableFilter(table.filter, filterBounds);
    const shouldUpdateFilteredRows = !!table.filter || !!filter;
    const resizedTable: SpreadsheetTable = {
      ...table,
      range,
      columns,
      ...(filter ? { filter } : {}),
    };
    if (!filter) delete resizedTable.filter;

    this.updateDocument((document) => {
      const target = document.tables[table.id];
      if (!target) return;
      if (table.showTotals) {
        this.clearTableTotalRowCells(document, table);
      }

      target.range = range;
      target.columns = columns.map((column) => ({
        ...column,
        ...withCalculatedFormulaOverrides(column.calculatedFormulaOverrides),
        ...(column.total ? { total: cloneTableColumnTotal(column.total) } : {}),
      }));
      if (filter) {
        target.filter = {
          criteria: Object.fromEntries(
            Object.entries(filter.criteria).map(([col, criterion]) => [
              col,
              cloneFilterCriterion(criterion),
            ]),
          ) as Record<number, WorksheetFilterCriterion>,
          ...(filter.sort ? { sort: this.cloneFilterSort(filter.sort) } : {}),
        };
      } else {
        delete target.filter;
      }
      if (shouldUpdateFilteredRows) {
        const targetSheet = document.sheets[target.sheetId];
        if (targetSheet) {
          targetSheet.filteredRows = this.evaluateFilterRegionsForSheet(targetSheet, document.tables);
        }
      }
      this.applyTableCalculatedColumnCells(document, target);
      if (target.showTotals) {
        this.applyTableTotalRowCells(document, target);
      }
    }, { formulaPlan: "rebuild", reapplyFilters: false });

    return this.cloneTable(resizedTable);
  }

  setTableTotalRow(tableIdOrName: string, showTotals: boolean): SpreadsheetTable | null {
    const table = this.resolveTable(tableIdOrName);
    if (!table || !!table.showTotals === showTotals) return null;

    const sheet = this.state.sheets[table.sheetId];
    if (!sheet) return null;

    const currentBounds = getSpreadsheetTableBounds(table);
    const nextBounds = showTotals
      ? {
          topLeft: { ...currentBounds.topLeft },
          bottomRight: {
            row: currentBounds.bottomRight.row + 1,
            col: currentBounds.bottomRight.col,
          },
        }
      : {
          topLeft: { ...currentBounds.topLeft },
          bottomRight: {
            row: currentBounds.bottomRight.row - 1,
            col: currentBounds.bottomRight.col,
          },
        };

    const normalizedBounds = this.normalizeTableBounds(nextBounds.topLeft, nextBounds.bottomRight);
    if (!normalizedBounds) return null;
    if (this.hasPivotGeneratedRegionIntersection(table.sheetId, normalizedBounds)) {
      return null;
    }
    if (showTotals && this.rowSegmentHasContent(sheet, nextBounds.bottomRight.row, nextBounds)) {
      return null;
    }
    if (this.tableBoundsOverlapOtherTable(table, normalizedBounds)) {
      return null;
    }

    const nextTable: SpreadsheetTable = {
      ...table,
      range: boundsToCellRange(normalizedBounds),
      ...(showTotals ? { showTotals: true } : {}),
    };
    if (!showTotals) delete nextTable.showTotals;

    this.updateDocument((document) => {
      const target = document.tables[table.id];
      if (!target) return;
      if (table.showTotals) {
        this.clearTableTotalRowCells(document, table);
      }

      target.range = boundsToCellRange(normalizedBounds);
      if (showTotals) {
        target.showTotals = true;
      } else {
        delete target.showTotals;
      }

      if (target.filter || table.filter) {
        const targetSheet = document.sheets[target.sheetId];
        if (targetSheet) {
          targetSheet.filteredRows = this.evaluateFilterRegionsForSheet(targetSheet, document.tables);
        }
      }
      if (target.showTotals) {
        this.applyTableTotalRowCells(document, target);
      }
    }, { formulaPlan: "rebuild", reapplyFilters: false });

    return this.cloneTable(nextTable);
  }

  setTableColumnTotal(
    tableIdOrName: string,
    columnIdOrIndex: string | number,
    totalFunction: SpreadsheetTableTotalFunction,
  ): SpreadsheetTable | null {
    const table = this.resolveTable(tableIdOrName);
    if (!table) return null;
    if (totalFunction !== "none" && !TABLE_TOTAL_SUBTOTAL_FUNCTIONS[totalFunction]) {
      return null;
    }

    const columnIndex = this.resolveTableColumnIndex(table, columnIdOrIndex);
    if (columnIndex < 0) return null;

    const currentColumn = table.columns[columnIndex];
    if (!currentColumn) return null;
    const currentFunction = currentColumn.total?.function ?? "none";
    if (currentFunction === totalFunction) return null;

    const columns = table.columns.map((column, index) => {
      if (index !== columnIndex) {
        return {
          ...column,
          ...(column.total ? { total: cloneTableColumnTotal(column.total) } : {}),
        };
      }

      const nextColumn: SpreadsheetTableColumn = { ...column };
      if (totalFunction === "none") {
        delete nextColumn.total;
      } else {
        nextColumn.total = { function: totalFunction };
      }
      return nextColumn;
    });
    const nextTable: SpreadsheetTable = {
      ...table,
      columns,
    };

    this.updateDocument((document) => {
      const target = document.tables[table.id];
      if (!target) return;
      target.columns = columns.map((column) => ({
        ...column,
        ...(column.total ? { total: cloneTableColumnTotal(column.total) } : {}),
      }));
      if (target.showTotals) {
        this.applyTableTotalRowCells(document, target);
      }
    }, { recalc: !!table.showTotals, reapplyFilters: false });

    return this.cloneTable(nextTable);
  }

  setTableStyleOptions(
    tableIdOrName: string,
    options: Partial<SpreadsheetTableStyleOptions>,
  ): SpreadsheetTable | null {
    const table = this.resolveTable(tableIdOrName);
    if (!table) return null;

    const currentStyle = normalizeSpreadsheetTableStyleOptions(undefined, table.style);
    const nextStyle = normalizeSpreadsheetTableStyleOptions(options, table.style);
    if (!nextStyle.showHeaderRow) {
      nextStyle.showFilterButtons = false;
    }
    const shouldClearTableFilter = !nextStyle.showHeaderRow && !!table.filter;
    if (this.tableStyleOptionsEqual(currentStyle, nextStyle) && !shouldClearTableFilter) {
      return null;
    }

    const nextTable: SpreadsheetTable = {
      ...table,
      style: nextStyle,
    };
    if (shouldClearTableFilter) {
      delete nextTable.filter;
    }

    this.updateDocument((document) => {
      const target = document.tables[table.id];
      if (!target) return;
      target.style = { ...nextStyle };
      if (!nextStyle.showHeaderRow && target.filter) {
        delete target.filter;
        const targetSheet = document.sheets[target.sheetId];
        if (targetSheet) {
          targetSheet.filteredRows = this.evaluateFilterRegionsForSheet(targetSheet, document.tables);
        }
      }
    }, { recalc: false, reapplyFilters: false });

    return this.cloneTable(nextTable);
  }

  renameTable(tableIdOrName: string, name: string): boolean {
    const table = this.resolveTable(tableIdOrName);
    if (!table) return false;

    const nextName = name.trim();
    if (nextName === table.name) return false;
    if (!this.isTableNameAvailable(nextName, table.id)) return false;

    this.updateDocument((document) => {
      const target = document.tables[table.id];
      if (!target) return;
      const previousName = target.name;
      target.name = nextName;

      for (const column of target.columns) {
        if (!column.calculatedFormula) continue;
        column.calculatedFormula = renameTableRefsInFormula(
          column.calculatedFormula,
          previousName,
          nextName,
        );
      }

      for (const worksheet of Object.values(document.sheets)) {
        for (const cell of Object.values(worksheet.cells)) {
          const nextInput = renameTableRefsInFormula(
            cell.input,
            previousName,
            nextName,
          );
          if (nextInput !== cell.input) {
            cell.input = nextInput;
            parseInput(
              cell,
              this.numericBackend,
              this.locale,
              this.dateOrderPreference,
              this.decimalSeparator,
              this.thousandsSeparator,
              this.functionLanguage,
              "canonical",
              this.formulaFunctionRegistry,
            );
          }
        }
      }

      this.rebuildFormulaPlan(document);
    }, { formulaPlan: "preserve", reapplyFilters: false });

    return true;
  }

  removeTable(tableIdOrName: string): boolean {
    const table = this.resolveTable(tableIdOrName);
    if (!table) return false;
    const shouldUpdateFilteredRows = !!table.filter;

    this.updateDocument((document) => {
      delete document.tables[table.id];
      if (shouldUpdateFilteredRows) {
        const targetSheet = document.sheets[table.sheetId];
        if (targetSheet) {
          targetSheet.filteredRows = this.evaluateFilterRegionsForSheet(targetSheet, document.tables);
        }
      }
    }, { formulaPlan: "rebuild", reapplyFilters: false });

    return true;
  }

  insertTableRows(
    tableIdOrName: string,
    startBodyRowIndex: number,
    count: number = 1,
  ): SpreadsheetTable | null {
    const table = this.resolveTable(tableIdOrName);
    const normalizedCount = this.normalizeStructuralCount(count);
    if (!table || normalizedCount === null) return null;

    const metrics = this.getTableBodyRowMetrics(table);
    if (
      !Number.isInteger(startBodyRowIndex)
      || startBodyRowIndex < 0
      || startBodyRowIndex > metrics.bodyRowCount
    ) {
      return null;
    }

    const nextBounds = {
      topLeft: { ...metrics.bounds.topLeft },
      bottomRight: {
        row: metrics.bounds.bottomRight.row + normalizedCount,
        col: metrics.bounds.bottomRight.col,
      },
    };
    if (!this.normalizeTableBounds(nextBounds.topLeft, nextBounds.bottomRight)) return null;

    const startRow = table.showTotals
      ? Math.min(metrics.bodyStartRow + startBodyRowIndex, metrics.bounds.bottomRight.row)
      : metrics.bodyStartRow + startBodyRowIndex;
    const inserted = this.applyRowStructuralEdit(
      table.sheetId,
      startRow,
      normalizedCount,
      "insert",
      { tableId: table.id, bounds: nextBounds },
    );

    return inserted ? this.getTable(table.id) ?? null : null;
  }

  deleteTableRows(
    tableIdOrName: string,
    startBodyRowIndex: number,
    count: number = 1,
  ): SpreadsheetTable | null {
    const table = this.resolveTable(tableIdOrName);
    const normalizedCount = this.normalizeStructuralCount(count);
    if (!table || normalizedCount === null) return null;

    const metrics = this.getTableBodyRowMetrics(table);
    if (
      metrics.bodyRowCount <= 0
      || !Number.isInteger(startBodyRowIndex)
      || startBodyRowIndex < 0
      || startBodyRowIndex >= metrics.bodyRowCount
    ) {
      return null;
    }

    const actualCount = Math.min(normalizedCount, metrics.bodyRowCount - startBodyRowIndex);
    const nextBounds = {
      topLeft: { ...metrics.bounds.topLeft },
      bottomRight: {
        row: metrics.bounds.bottomRight.row - actualCount,
        col: metrics.bounds.bottomRight.col,
      },
    };
    if (!this.normalizeTableBounds(nextBounds.topLeft, nextBounds.bottomRight)) return null;

    const deleted = this.applyRowStructuralEdit(
      table.sheetId,
      metrics.bodyStartRow + startBodyRowIndex,
      actualCount,
      "delete",
      { tableId: table.id, bounds: nextBounds },
    );

    return deleted ? this.getTable(table.id) ?? null : null;
  }

  removeTableDuplicates(
    tableIdOrName: string,
    columnIndexes: readonly number[],
  ): SpreadsheetTableRemoveDuplicatesResult | null {
    const table = this.resolveTable(tableIdOrName);
    if (!table) return null;

    const sheet = this.state.sheets[table.sheetId];
    if (!sheet) return null;

    const metrics = this.getTableBodyRowMetrics(table);
    const duplicateColumnIndexes = this.normalizeTableDuplicateColumnIndexes(table, columnIndexes);
    if (duplicateColumnIndexes.length === 0) return null;

    if (metrics.bodyRowCount <= 0) {
      return {
        table: this.cloneTable(table),
        removedRowCount: 0,
        uniqueRowCount: 0,
      };
    }

    const bodyBounds = getSpreadsheetTableDataBodyBounds(table);
    if (
      !bodyBounds
      || this.hasPivotGeneratedRegionIntersection(table.sheetId, bodyBounds)
      || this.hasMergeInRange(table.sheetId, bodyBounds)
      || this.hasSpillInRange(sheet, bodyBounds)
    ) {
      return null;
    }

    const rowPlan = this.getTableRemoveDuplicatesRowPlan(sheet, table, duplicateColumnIndexes);
    if (rowPlan.duplicateRows.length === 0) {
      return {
        table: this.cloneTable(table),
        removedRowCount: 0,
        uniqueRowCount: rowPlan.keepRows.length,
      };
    }

    const nextBounds = {
      topLeft: { ...metrics.bounds.topLeft },
      bottomRight: {
        row: metrics.bounds.bottomRight.row - rowPlan.duplicateRows.length,
        col: metrics.bounds.bottomRight.col,
      },
    };
    const normalizedBounds = this.normalizeTableBounds(nextBounds.topLeft, nextBounds.bottomRight);
    if (!normalizedBounds) return null;

    this.updateDocument((document) => {
      const target = document.tables[table.id];
      const targetSheet = document.sheets[table.sheetId];
      if (!target || !targetSheet) return;

      this.applyTableRemoveDuplicatesRows(document, target, rowPlan.keepRows, normalizedBounds);
    }, { formulaPlan: "rebuild" });

    const updatedTable = this.getTable(table.id);
    return updatedTable
      ? {
          table: updatedTable,
          removedRowCount: rowPlan.duplicateRows.length,
          uniqueRowCount: rowPlan.keepRows.length,
        }
      : null;
  }

  sortTableByColumns(
    tableIdOrName: string,
    sortKeys: readonly SpreadsheetTableSortKey[],
  ): SpreadsheetTableSortResult | null {
    const table = this.resolveTable(tableIdOrName);
    if (!table) return null;

    return this.sortTableByValueKeys(
      { kind: "table", sheetId: table.sheetId, tableId: table.id },
      sortKeys,
    );
  }

  insertTableColumns(
    tableIdOrName: string,
    startColumnIndex: number,
    count: number = 1,
  ): SpreadsheetTable | null {
    const table = this.resolveTable(tableIdOrName);
    const normalizedCount = this.normalizeStructuralCount(count);
    if (!table || normalizedCount === null) return null;

    const bounds = getSpreadsheetTableBounds(table);
    const columnCount = bounds.bottomRight.col - bounds.topLeft.col + 1;
    if (
      !Number.isInteger(startColumnIndex)
      || startColumnIndex < 0
      || startColumnIndex > columnCount
    ) {
      return null;
    }

    const nextBounds = {
      topLeft: { ...bounds.topLeft },
      bottomRight: {
        row: bounds.bottomRight.row,
        col: bounds.bottomRight.col + normalizedCount,
      },
    };
    if (!this.normalizeTableBounds(nextBounds.topLeft, nextBounds.bottomRight)) return null;

    const startCol = bounds.topLeft.col + startColumnIndex;
    const inserted = this.applyColumnStructuralEdit(
      table.sheetId,
      startCol,
      normalizedCount,
      "insert",
      { tableId: table.id, bounds: nextBounds },
    );

    return inserted ? this.getTable(table.id) ?? null : null;
  }

  deleteTableColumns(
    tableIdOrName: string,
    startColumnIndex: number,
    count: number = 1,
  ): SpreadsheetTable | null {
    const table = this.resolveTable(tableIdOrName);
    const normalizedCount = this.normalizeStructuralCount(count);
    if (!table || normalizedCount === null) return null;

    const bounds = getSpreadsheetTableBounds(table);
    const columnCount = bounds.bottomRight.col - bounds.topLeft.col + 1;
    if (
      columnCount <= 1
      || !Number.isInteger(startColumnIndex)
      || startColumnIndex < 0
      || startColumnIndex >= columnCount
    ) {
      return null;
    }

    const actualCount = Math.min(normalizedCount, columnCount - startColumnIndex);
    if (columnCount - actualCount < 1) return null;

    const nextBounds = {
      topLeft: { ...bounds.topLeft },
      bottomRight: {
        row: bounds.bottomRight.row,
        col: bounds.bottomRight.col - actualCount,
      },
    };
    if (!this.normalizeTableBounds(nextBounds.topLeft, nextBounds.bottomRight)) return null;

    const deleted = this.applyColumnStructuralEdit(
      table.sheetId,
      bounds.topLeft.col + startColumnIndex,
      actualCount,
      "delete",
      { tableId: table.id, bounds: nextBounds },
    );

    return deleted ? this.getTable(table.id) ?? null : null;
  }

  getTable(tableIdOrName: string): SpreadsheetTable | undefined {
    const table = this.resolveTable(tableIdOrName);
    return table ? this.cloneTable(table) : undefined;
  }

  getTables(): Record<string, SpreadsheetTable> {
    return cloneSpreadsheetTables(this.state.tables);
  }

  resolvePivotSource(source: PivotSource): ResolvedPivotSource {
    return resolvePivotSourceData(source, {
      grid: this.state.config,
      hasSheet: (sheetId) => !!this.state.sheets[sheetId],
      getTable: (tableId) => this.state.tables[tableId],
      getCellData: (sheetId, row, col) => this.getCellData(sheetId, row, col),
      numericBackend: this.numericBackend,
    });
  }

  addPivotSource(source: PivotSource): PivotSource | null {
    if (this.state.pivotSources[source.id]) return null;

    const nextSource = clonePivotSource(source);
    this.resolvePivotSource(nextSource);
    this.updateDocument((document) => {
      document.pivotSources[nextSource.id] = clonePivotSource(nextSource);
    }, { recalc: false, reapplyFilters: false });

    return clonePivotSource(nextSource);
  }

  getPivotSource(sourceId: PivotSourceId): PivotSource | undefined {
    const source = this.state.pivotSources[sourceId];
    return source ? clonePivotSource(source) : undefined;
  }

  getPivotSources(): Record<PivotSourceId, PivotSource> {
    return clonePivotSources(this.state.pivotSources);
  }

  updatePivotSource(source: PivotSource): PivotSourceUpdateResult {
    const previousSource = this.state.pivotSources[source.id];
    if (!previousSource) {
      return {
        ok: false,
        error: {
          code: "missingSource",
          message: `Pivot source "${source.id}" does not exist.`,
          sourceId: source.id,
        },
      };
    }

    const nextSource = {
      ...clonePivotSource(source),
      revision: previousSource.revision + 1,
    };
    const affectedPivotTables = Object.values(this.state.pivotTables)
      .filter((pivotTable) => pivotTable.sourceId === source.id);
    let resolvedSource: ResolvedPivotSource;
    try {
      resolvedSource = this.resolvePivotSource(nextSource);
    } catch (error) {
      const refreshError = this.createPivotRefreshError(error, {
        sourceId: source.id,
      });
      this.recordPivotRefreshErrors(
        affectedPivotTables.map((pivotTable) => pivotTable.id),
        refreshError,
      );
      return { ok: false, error: refreshError };
    }

    const nextArtifacts = new Map<PivotTableId, ComputedPivotArtifacts>();
    const affectedPivotTableIds = new Set(
      affectedPivotTables.map((pivotTable) => pivotTable.id),
    );
    const proposedRegions: Array<{
      pivotTableId: PivotTableId;
      region: PivotGeneratedRegion;
    }> = [];
    for (const pivotTable of affectedPivotTables) {
      try {
        const artifacts = this.computePivotArtifacts(
          resolvedSource,
          pivotTable.definition,
          {
            sheetId: pivotTable.sheetId,
            anchor: pivotTable.anchor,
          },
        );
        const dependencyError = this.preflightPivotDependencyCycle(
          resolvedSource,
          [
            artifacts.region,
            this.pivotResultStates.get(pivotTable.id)?.region ?? null,
          ],
          {
            pivotTableId: pivotTable.id,
            sourceId: source.id,
          },
        );
        if (dependencyError) {
          this.recordPivotRefreshErrors([pivotTable.id], dependencyError);
          return { ok: false, error: dependencyError };
        }
        const placementError = this.preflightPivotPlacement(
          pivotTable.id,
          source.id,
          artifacts.region,
          {
            excludePivotTableIds: affectedPivotTableIds,
            proposedRegions,
            sourceOverride: nextSource,
          },
        );
        if (placementError) {
          this.recordPivotRefreshErrors([pivotTable.id], placementError);
          return { ok: false, error: placementError };
        }
        nextArtifacts.set(pivotTable.id, artifacts);
        proposedRegions.push({
          pivotTableId: pivotTable.id,
          region: artifacts.region,
        });
      } catch (error) {
        const refreshError = this.createPivotRefreshError(error, {
          pivotTableId: pivotTable.id,
          sourceId: source.id,
        });
        this.recordPivotRefreshErrors([pivotTable.id], refreshError);
        return { ok: false, error: refreshError };
      }
    }

    const refreshedPivotTables: SpreadsheetPivotTable[] = [];
    this.updateDocument((document) => {
      document.pivotSources[source.id] = clonePivotSource(nextSource);
      for (const pivotTable of affectedPivotTables) {
        const nextPivotTable: SpreadsheetPivotTable = {
          ...pivotTable,
          definition: clonePivotDefinition(pivotTable.definition),
          resultRevision: pivotTable.resultRevision + 1,
        };
        const artifacts = nextArtifacts.get(pivotTable.id);
        if (!artifacts) continue;
        document.pivotTables[pivotTable.id] = nextPivotTable;
        this.pivotResultStates.set(pivotTable.id, {
          pivotTableId: pivotTable.id,
          sourceRevision: nextSource.revision,
          resultRevision: nextPivotTable.resultRevision,
          result: artifacts.result,
          layout: artifacts.layout,
          region: artifacts.region,
        });
        refreshedPivotTables.push(cloneSpreadsheetPivotTable(nextPivotTable));
      }
    }, { reapplyFilters: false });

    return {
      ok: true,
      source: clonePivotSource(nextSource),
      pivotTables: refreshedPivotTables,
    };
  }

  removePivotSource(sourceId: PivotSourceId): boolean {
    if (!this.state.pivotSources[sourceId]) return false;
    if (
      Object.values(this.state.pivotTables).some(
        (pivotTable) => pivotTable.sourceId === sourceId,
      )
    ) {
      return false;
    }

    this.updateDocument((document) => {
      delete document.pivotSources[sourceId];
    }, { recalc: false, reapplyFilters: false });
    return true;
  }

  createPivotTable(input: CreatePivotTableInput): PivotTableRefreshResult {
    const source = this.state.pivotSources[input.sourceId];
    if (!source) {
      return {
        ok: false,
        error: {
          code: "missingSource",
          message: `Pivot source "${input.sourceId}" does not exist.`,
          sourceId: input.sourceId,
        },
      };
    }

    const name = input.name?.trim() || this.nextDefaultPivotTableName();
    const nameError = this.validatePivotTableName(name);
    if (nameError) return { ok: false, error: nameError };

    const definition = clonePivotDefinition(input.definition);
    let artifacts: ComputedPivotArtifacts;
    try {
      const resolvedSource = this.resolvePivotSource(source);
      artifacts = this.computePivotArtifacts(resolvedSource, definition, {
        sheetId: input.sheetId,
        anchor: input.anchor,
      });
      const dependencyError = this.preflightPivotDependencyCycle(
        resolvedSource,
        [artifacts.region],
        { sourceId: input.sourceId },
      );
      if (dependencyError) {
        return { ok: false, error: dependencyError };
      }
    } catch (error) {
      return {
        ok: false,
        error: this.createPivotRefreshError(error, {
          sourceId: input.sourceId,
        }),
      };
    }

    const placementError = this.preflightPivotPlacement(
      undefined,
      input.sourceId,
      artifacts.region,
    );
    if (placementError) return { ok: false, error: placementError };

    const pivotTable: SpreadsheetPivotTable = {
      id: this.nextPivotTableId(),
      name,
      sourceId: input.sourceId,
      sheetId: input.sheetId,
      anchor: { ...input.anchor },
      definition,
      resultRevision: 1,
    };
    const resultState: PivotTableResultState = {
      pivotTableId: pivotTable.id,
      sourceRevision: source.revision,
      resultRevision: pivotTable.resultRevision,
      result: artifacts.result,
      layout: artifacts.layout,
      region: artifacts.region,
    };
    this.updateDocument((document) => {
      document.pivotTables[pivotTable.id] = cloneSpreadsheetPivotTable(pivotTable);
      this.pivotResultStates.set(pivotTable.id, resultState);
    }, { reapplyFilters: false });

    return {
      ok: true,
      pivotTable: cloneSpreadsheetPivotTable(pivotTable),
      resultState: clonePivotTableResultState(resultState),
    };
  }

  getPivotTable(pivotTableIdOrName: string): SpreadsheetPivotTable | undefined {
    const pivotTable = this.resolvePivotTable(pivotTableIdOrName);
    return pivotTable ? cloneSpreadsheetPivotTable(pivotTable) : undefined;
  }

  getPivotTables(): Record<PivotTableId, SpreadsheetPivotTable> {
    return cloneSpreadsheetPivotTables(this.state.pivotTables);
  }

  getPivotTableResultState(
    pivotTableIdOrName: string,
  ): PivotTableResultState | undefined {
    const pivotTable = this.resolvePivotTable(pivotTableIdOrName);
    if (!pivotTable) return undefined;
    const resultState = this.pivotResultStates.get(pivotTable.id);
    return resultState ? clonePivotTableResultState(resultState) : undefined;
  }

  refreshPivotTable(pivotTableIdOrName: string): PivotTableRefreshResult {
    const pivotTable = this.resolvePivotTable(pivotTableIdOrName);
    if (!pivotTable) {
      return {
        ok: false,
        error: {
          code: "missingPivotTable",
          message: `PivotTable "${pivotTableIdOrName}" does not exist.`,
        },
      };
    }
    const source = this.state.pivotSources[pivotTable.sourceId];
    if (!source) {
      return this.failPivotTableRefresh(pivotTable, {
        code: "missingSource",
        message: `Pivot source "${pivotTable.sourceId}" does not exist.`,
        pivotTableId: pivotTable.id,
        sourceId: pivotTable.sourceId,
      });
    }

    try {
      const resolvedSource = this.resolvePivotSource(source);
      const artifacts = this.computePivotArtifacts(
        resolvedSource,
        pivotTable.definition,
        {
          sheetId: pivotTable.sheetId,
          anchor: pivotTable.anchor,
        },
      );
      const dependencyError = this.preflightPivotDependencyCycle(
        resolvedSource,
        [
          artifacts.region,
          this.pivotResultStates.get(pivotTable.id)?.region ?? null,
        ],
        {
          pivotTableId: pivotTable.id,
          sourceId: pivotTable.sourceId,
        },
      );
      if (dependencyError) {
        return this.failPivotTableRefresh(pivotTable, dependencyError);
      }
      const placementError = this.preflightPivotPlacement(
        pivotTable.id,
        pivotTable.sourceId,
        artifacts.region,
        { excludePivotTableIds: new Set([pivotTable.id]) },
      );
      if (placementError) {
        return this.failPivotTableRefresh(pivotTable, placementError);
      }
      return this.commitPivotTableResult(
        pivotTable,
        pivotTable.definition,
        artifacts,
        true,
      );
    } catch (error) {
      return this.failPivotTableRefresh(
        pivotTable,
        this.createPivotRefreshError(error, {
          pivotTableId: pivotTable.id,
          sourceId: pivotTable.sourceId,
        }),
      );
    }
  }

  updatePivotTableDefinition(
    pivotTableIdOrName: string,
    definition: PivotDefinition,
  ): PivotTableRefreshResult {
    const pivotTable = this.resolvePivotTable(pivotTableIdOrName);
    if (!pivotTable) {
      return {
        ok: false,
        error: {
          code: "missingPivotTable",
          message: `PivotTable "${pivotTableIdOrName}" does not exist.`,
        },
      };
    }
    const source = this.state.pivotSources[pivotTable.sourceId];
    if (!source) {
      return this.failPivotTableRefresh(pivotTable, {
        code: "missingSource",
        message: `Pivot source "${pivotTable.sourceId}" does not exist.`,
        pivotTableId: pivotTable.id,
        sourceId: pivotTable.sourceId,
      });
    }

    const nextDefinition = clonePivotDefinition(definition);
    try {
      const resolvedSource = this.resolvePivotSource(source);
      const artifacts = this.computePivotArtifacts(
        resolvedSource,
        nextDefinition,
        {
          sheetId: pivotTable.sheetId,
          anchor: pivotTable.anchor,
        },
      );
      const dependencyError = this.preflightPivotDependencyCycle(
        resolvedSource,
        [
          artifacts.region,
          this.pivotResultStates.get(pivotTable.id)?.region ?? null,
        ],
        {
          pivotTableId: pivotTable.id,
          sourceId: pivotTable.sourceId,
        },
      );
      if (dependencyError) {
        return this.failPivotTableRefresh(pivotTable, dependencyError);
      }
      const placementError = this.preflightPivotPlacement(
        pivotTable.id,
        pivotTable.sourceId,
        artifacts.region,
        { excludePivotTableIds: new Set([pivotTable.id]) },
      );
      if (placementError) {
        return this.failPivotTableRefresh(pivotTable, placementError);
      }
      return this.commitPivotTableResult(
        pivotTable,
        nextDefinition,
        artifacts,
        false,
      );
    } catch (error) {
      return this.failPivotTableRefresh(
        pivotTable,
        this.createPivotRefreshError(error, {
          pivotTableId: pivotTable.id,
          sourceId: pivotTable.sourceId,
        }),
      );
    }
  }

  movePivotTable(
    pivotTableIdOrName: string,
    destination: PivotTableDestination,
  ): PivotTableRefreshResult {
    const pivotTable = this.resolvePivotTable(pivotTableIdOrName);
    if (!pivotTable) {
      return {
        ok: false,
        error: {
          code: "missingPivotTable",
          message: `PivotTable "${pivotTableIdOrName}" does not exist.`,
        },
      };
    }
    const previousResultState = this.pivotResultStates.get(pivotTable.id);
    if (!previousResultState?.result || !previousResultState.layout) {
      return this.failPivotTableRefresh(pivotTable, {
        code: "invalidDestination",
        message: `PivotTable "${pivotTable.name}" has no valid result to place.`,
        pivotTableId: pivotTable.id,
        sourceId: pivotTable.sourceId,
      });
    }

    const region = createPivotGeneratedRegion(
      destination.sheetId,
      destination.anchor,
      previousResultState.layout,
    );
    const source = this.state.pivotSources[pivotTable.sourceId];
    if (source) {
      try {
        const resolvedSource = this.resolvePivotSource(source);
        const dependencyError = this.preflightPivotDependencyCycle(
          resolvedSource,
          [region],
          {
            pivotTableId: pivotTable.id,
            sourceId: pivotTable.sourceId,
          },
          { excludeActivePivotTableIds: new Set([pivotTable.id]) },
        );
        if (dependencyError) {
          return this.failPivotTableRefresh(pivotTable, dependencyError);
        }
      } catch (error) {
        if (!(error instanceof PivotSourceResolutionError)) throw error;
        // Moving a retained result remains allowed when its source cannot currently refresh.
      }
    }
    const placementError = this.preflightPivotPlacement(
      pivotTable.id,
      pivotTable.sourceId,
      region,
      { excludePivotTableIds: new Set([pivotTable.id]) },
    );
    if (placementError) {
      return this.failPivotTableRefresh(pivotTable, placementError);
    }

    const nextPivotTable: SpreadsheetPivotTable = {
      ...pivotTable,
      sheetId: destination.sheetId,
      anchor: { ...destination.anchor },
      definition: clonePivotDefinition(pivotTable.definition),
    };
    const retainedError = previousResultState.lastRefreshError
      && !this.isPivotPlacementError(previousResultState.lastRefreshError)
      && previousResultState.lastRefreshError.code !== "dependencyCycle"
      ? {
          ...previousResultState.lastRefreshError,
          ...(previousResultState.lastRefreshError.blockingRegion
            ? {
                blockingRegion: clonePivotBlockingRegion(
                  previousResultState.lastRefreshError.blockingRegion,
                ),
              }
            : {}),
        }
      : undefined;
    const nextResultState: PivotTableResultState = {
      ...previousResultState,
      region,
      ...(retainedError ? { lastRefreshError: retainedError } : {}),
    };
    if (!retainedError) delete nextResultState.lastRefreshError;

    this.updateDocument((document) => {
      document.pivotTables[pivotTable.id] = cloneSpreadsheetPivotTable(nextPivotTable);
      this.pivotResultStates.set(pivotTable.id, nextResultState);
    }, { reapplyFilters: false });

    return {
      ok: true,
      pivotTable: cloneSpreadsheetPivotTable(nextPivotTable),
      resultState: clonePivotTableResultState(nextResultState),
    };
  }

  renamePivotTable(pivotTableIdOrName: string, name: string): boolean {
    const pivotTable = this.resolvePivotTable(pivotTableIdOrName);
    if (!pivotTable) return false;

    const nextName = name.trim();
    if (nextName === pivotTable.name) return false;
    if (this.validatePivotTableName(nextName, pivotTable.id)) return false;

    this.updateDocument((document) => {
      const target = document.pivotTables[pivotTable.id];
      if (target) target.name = nextName;
    }, { recalc: false, reapplyFilters: false });
    return true;
  }

  removePivotTable(pivotTableIdOrName: string): boolean {
    const pivotTable = this.resolvePivotTable(pivotTableIdOrName);
    if (!pivotTable) return false;

    this.updateDocument((document) => {
      delete document.pivotTables[pivotTable.id];
      this.pivotResultStates.delete(pivotTable.id);
    }, { reapplyFilters: false });
    return true;
  }

  canMergeRange(
    sheetId: string,
    bounds: RectBounds,
    mode: MergeSelectionMode = "all",
  ): MergeCommandResult {
    const sheet = this.state.sheets[sheetId];
    const normalized = normalizeBounds(bounds);
    const result = canMergeBounds(sheet, normalized, mode);
    if (
      result.ok
      && result.changed !== false
      && this.hasPivotGeneratedRegionIntersection(sheetId, normalized)
    ) {
      return { ok: false, reason: "protected-region" };
    }
    return result;
  }

  mergeRange(
    sheetId: string,
    bounds: RectBounds,
    mode: MergeSelectionMode = "all",
  ): MergeCommandResult {
    const preflight = this.canMergeRange(sheetId, bounds, mode);
    if (!preflight.ok || preflight.changed === false) return preflight;

    this.updateDocument((document) => {
      const sheet = document.sheets[sheetId];
      if (!sheet) return;

      const targets = getMergeTargets(bounds, mode);
      const merges = ensureSheetMerges(sheet);

      for (const target of targets) {
        const anchor = target.topLeft;
        const anchorKey = cellKey(anchor.row, anchor.col);
        merges[anchorKey] = boundsToRegion(target);

        for (let row = target.topLeft.row; row <= target.bottomRight.row; row++) {
          for (let col = target.topLeft.col; col <= target.bottomRight.col; col++) {
            if (row === anchor.row && col === anchor.col) continue;
            delete sheet.cells[cellKey(row, col)];
          }
        }
      }

      this.rebuildFormulaPlan(document);
    });

    return { ok: true, changed: true };
  }

  hasMergeInRange(sheetId: string, bounds: RectBounds): boolean {
    const sheet = this.state.sheets[sheetId];
    if (!sheet) return false;
    return findIntersectingMerges(sheet, normalizeBounds(bounds)).length > 0;
  }

  splitRange(sheetId: string, bounds: RectBounds): boolean {
    if (!this.hasMergeInRange(sheetId, bounds)) return false;

    this.updateDocument((document) => {
      const sheet = document.sheets[sheetId];
      if (!sheet) return;

      const merges = ensureSheetMerges(sheet);
      for (const { key } of findIntersectingMerges(sheet, normalizeBounds(bounds))) {
        delete merges[key];
      }
    });

    return true;
  }

  /**
   * Sets the pixel width for a column on a sheet, clamped to a minimum width.
   */
  setColumnWidth(sheetId: string, col: number, width: number): void {
    this.setColumnWidths(sheetId, [{ col, width }]);
  }

  /**
   * Applies a batch of column width writes. A null width clears the override.
   */
  setColumnWidths(sheetId: string, writes: Iterable<ColumnWidthWrite>): boolean {
    const entries = new Map<number, number | null>();
    for (const write of writes) {
      entries.set(write.col, write.width === null ? null : Math.max(30, write.width));
    }
    if (entries.size === 0) return false;

    const currentSheet = this.state.sheets[sheetId];
    if (!currentSheet) return false;

    let changed = false;
    for (const [col, width] of entries) {
      const currentWidth = currentSheet.columnWidths[col];
      if (width === null) {
        if (currentWidth !== undefined) {
          changed = true;
          break;
        }
        continue;
      }

      if (currentWidth !== width) {
        changed = true;
        break;
      }
    }
    if (!changed) return false;

    this.updateDocument((document) => {
      const sheet = document.sheets[sheetId];
      if (!sheet) return;
      for (const [col, width] of entries) {
        if (width === null) {
          delete sheet.columnWidths[col];
        } else {
          sheet.columnWidths[col] = width;
        }
      }
    }, { recalc: false });

    return true;
  }

  /**
   * Sets the pixel height for a row on a sheet, clamped to a minimum height.
   */
  setRowHeight(sheetId: string, row: number, height: number): void {
    this.updateDocument((document) => {
      const sheet = document.sheets[sheetId];
      if (!sheet) return;
      sheet.rowHeights[row] = Math.max(MIN_ROW_HEIGHT, height);
    }, { recalc: false });
  }

  setFreezePanes(sheetId: string, frozenRows: number, frozenColumns: number): boolean {
    const sheet = this.state.sheets[sheetId];
    if (!sheet) return false;

    const nextFrozenRows = this.normalizeFreezePaneCount(frozenRows, this.state.config.rows);
    const nextFrozenColumns = this.normalizeFreezePaneCount(frozenColumns, this.state.config.cols);
    if (
      (sheet.frozenRows ?? 0) === nextFrozenRows &&
      (sheet.frozenColumns ?? 0) === nextFrozenColumns
    ) {
      return false;
    }

    this.updateDocument((document) => {
      const target = document.sheets[sheetId];
      if (!target) return;
      target.frozenRows = nextFrozenRows;
      target.frozenColumns = nextFrozenColumns;
    }, { recalc: false });

    return true;
  }

  hideRows(sheetId: string, startRow: number, count: number = 1): boolean {
    return this.setAxisHidden(sheetId, "row", startRow, count, true);
  }

  showRows(sheetId: string, startRow: number, count: number = 1): boolean {
    return this.setAxisHidden(sheetId, "row", startRow, count, false);
  }

  hideColumns(sheetId: string, startCol: number, count: number = 1): boolean {
    return this.setAxisHidden(sheetId, "column", startCol, count, true);
  }

  showColumns(sheetId: string, startCol: number, count: number = 1): boolean {
    return this.setAxisHidden(sheetId, "column", startCol, count, false);
  }

  isRowHidden(sheetId: string, row: number): boolean {
    const sheet = this.state.sheets[sheetId];
    return !!sheet?.hiddenRows?.[row] || !!sheet?.filteredRows?.[row];
  }

  isRowManuallyHidden(sheetId: string, row: number): boolean {
    return !!this.state.sheets[sheetId]?.hiddenRows?.[row];
  }

  isRowFiltered(sheetId: string, row: number): boolean {
    return !!this.state.sheets[sheetId]?.filteredRows?.[row];
  }

  getEffectiveHiddenRows(sheetId: string): Record<number, boolean> {
    const sheet = this.state.sheets[sheetId];
    return {
      ...(sheet?.hiddenRows ?? {}),
      ...(sheet?.filteredRows ?? {}),
    };
  }

  setFilteredRows(
    sheetId: string,
    rows: Iterable<number> | Record<number, boolean>,
  ): boolean {
    const sheet = this.state.sheets[sheetId];
    if (!sheet) return false;

    const nextFilteredRows = this.normalizeFilteredRows(rows);
    if (this.axisMapsEqual(sheet.filteredRows, nextFilteredRows)) {
      return false;
    }

    this.updateDocument((document) => {
      const targetSheet = document.sheets[sheetId];
      if (!targetSheet) return;
      targetSheet.filteredRows = nextFilteredRows;
    }, { reapplyFilters: false });

    return true;
  }

  clearFilteredRows(sheetId: string): boolean {
    const sheet = this.state.sheets[sheetId];
    if (!sheet || Object.keys(sheet.filteredRows ?? {}).length === 0) {
      return false;
    }

    this.updateDocument((document) => {
      const targetSheet = document.sheets[sheetId];
      if (!targetSheet) return;
      targetSheet.filteredRows = {};
    }, { reapplyFilters: false });

    return true;
  }

  applyRangeFilter(
    sheetId: string,
    bounds: RectBounds,
    criteria: Record<number, WorksheetFilterCriterion>,
  ): boolean {
    const sheet = this.state.sheets[sheetId];
    if (!sheet) return false;

    const normalized = normalizeBounds(bounds);
    const { rows, cols } = this.state.config;
    if (
      normalized.topLeft.row < 0
      || normalized.topLeft.col < 0
      || normalized.bottomRight.row >= rows
      || normalized.bottomRight.col >= cols
    ) {
      return false;
    }

    const nextFilter = {
      range: boundsToRegion(normalized),
      criteria: this.normalizeFilterCriteria(criteria, normalized),
      sort: this.getPreservedFilterSort(sheet.filters, normalized),
    };
    if (this.filtersEqual(sheet.filters, nextFilter)) {
      return false;
    }

    this.updateDocument((document) => {
      const targetSheet = document.sheets[sheetId];
      if (!targetSheet) return;
      const clonedFilter = cloneWorksheetFilter(nextFilter);
      if (!clonedFilter) return;
      targetSheet.filters = clonedFilter;
      targetSheet.filteredRows = this.evaluateFilterRegionsForSheet(targetSheet, document.tables);
    }, { reapplyFilters: false });

    return true;
  }

  applyFilterTarget(
    target: WorksheetFilterTarget,
    bounds: RectBounds,
    criteria: Record<number, WorksheetFilterCriterion>,
  ): boolean {
    if (target.kind === "range") {
      return this.applyRangeFilter(target.sheetId, bounds, criteria);
    }

    const table = this.resolveTableTarget(target);
    if (!table) return false;
    if (!this.isTableAutoFilterAvailable(table)) return false;

    const tableBounds = getSpreadsheetTableFilterBounds(table);
    if (!areBoundsEqual(tableBounds, normalizeBounds(bounds))) {
      return false;
    }

    return this.applyTableFilter(target, criteria);
  }

  clearRangeFilters(sheetId: string): boolean {
    const sheet = this.state.sheets[sheetId];
    if (!sheet) return false;
    if (!sheet.filters) {
      if (Object.keys(sheet.filteredRows ?? {}).length === 0) {
        return false;
      }
      if (this.hasActiveTableFilters(sheetId)) {
        return false;
      }
    }

    if (!sheet.filters && Object.keys(sheet.filteredRows ?? {}).length === 0) {
      return false;
    }

    this.updateDocument((document) => {
      const targetSheet = document.sheets[sheetId];
      if (!targetSheet) return;
      delete targetSheet.filters;
      targetSheet.filteredRows = this.evaluateFilterRegionsForSheet(targetSheet, document.tables);
    }, { reapplyFilters: false });

    return true;
  }

  clearFilterTarget(target: WorksheetFilterTarget): boolean {
    if (target.kind === "range") {
      return this.clearRangeFilters(target.sheetId);
    }

    return this.clearTableFilter(target);
  }

  setFilterColumnCriterion(
    sheetId: string,
    col: number,
    criterion: WorksheetFilterCriterion,
  ): boolean {
    const sheet = this.state.sheets[sheetId];
    if (!sheet?.filters) return false;

    const bounds = normalizeBounds(sheet.filters.range);
    if (col < bounds.topLeft.col || col > bounds.bottomRight.col) {
      return false;
    }

    return this.applyRangeFilter(sheetId, bounds, {
      ...sheet.filters.criteria,
      [col]: criterion,
    });
  }

  setFilterTargetColumnCriterion(
    target: WorksheetFilterTarget,
    col: number,
    criterion: WorksheetFilterCriterion,
  ): boolean {
    if (target.kind === "range") {
      return this.setFilterColumnCriterion(target.sheetId, col, criterion);
    }

    const table = this.resolveTableTarget(target);
    if (!table) return false;
    if (!this.isTableAutoFilterAvailable(table)) return false;

    const bounds = getSpreadsheetTableFilterBounds(table);
    if (col < bounds.topLeft.col || col > bounds.bottomRight.col) {
      return false;
    }

    return this.applyTableFilter(target, {
      ...(table.filter?.criteria ?? {}),
      [col]: criterion,
    });
  }

  clearFilterColumnCriterion(sheetId: string, col: number): boolean {
    const sheet = this.state.sheets[sheetId];
    if (!sheet?.filters?.criteria[col]) return false;

    const bounds = normalizeBounds(sheet.filters.range);
    const nextCriteria = { ...sheet.filters.criteria };
    delete nextCriteria[col];

    return this.applyRangeFilter(sheetId, bounds, nextCriteria);
  }

  clearFilterTargetColumnCriterion(target: WorksheetFilterTarget, col: number): boolean {
    if (target.kind === "range") {
      return this.clearFilterColumnCriterion(target.sheetId, col);
    }

    const table = this.resolveTableTarget(target);
    if (!table?.filter?.criteria[col]) return false;

    const nextCriteria = { ...table.filter.criteria };
    delete nextCriteria[col];
    return this.applyTableFilter(target, nextCriteria);
  }

  sortFilterByColumn(
    sheetId: string,
    sortCol: number,
    order: "asc" | "desc" = "asc",
  ): boolean {
    const sheet = this.state.sheets[sheetId];
    if (!sheet?.filters) return false;

    const bounds = normalizeBounds(sheet.filters.range);
    if (sortCol < bounds.topLeft.col || sortCol > bounds.bottomRight.col) {
      return false;
    }

    return this.sortRangeByColumn(sheetId, bounds, sortCol, order);
  }

  sortFilterTargetByColumn(
    target: WorksheetFilterTarget,
    sortCol: number,
    order: "asc" | "desc" = "asc",
  ): boolean {
    if (target.kind === "range") {
      return this.sortFilterByColumn(target.sheetId, sortCol, order);
    }

    return this.sortTableByColumn(target, sortCol, order);
  }

  sortFilterByColor(
    sheetId: string,
    sortCol: number,
    target: WorksheetColorTarget,
    color?: string,
  ): boolean {
    const sheet = this.state.sheets[sheetId];
    if (!sheet?.filters) return false;

    const bounds = normalizeBounds(sheet.filters.range);
    if (sortCol < bounds.topLeft.col || sortCol > bounds.bottomRight.col) {
      return false;
    }

    return this.sortRangeByColor(sheetId, bounds, sortCol, target, color);
  }

  sortFilterTargetByColor(
    filterTarget: WorksheetFilterTarget,
    sortCol: number,
    target: WorksheetColorTarget,
    color?: string,
  ): boolean {
    if (filterTarget.kind === "range") {
      return this.sortFilterByColor(filterTarget.sheetId, sortCol, target, color);
    }

    return this.sortTableByColor(filterTarget, sortCol, target, color);
  }

  sortRangeByColumn(
    sheetId: string,
    bounds: RectBounds,
    sortCol: number,
    order: "asc" | "desc" = "asc",
  ): boolean {
    const sheet = this.state.sheets[sheetId];
    if (!sheet) return false;

    const normalized = normalizeBounds(bounds);
    if (!this.canSortRange(sheetId, sheet, normalized, sortCol)) {
      return false;
    }

    const nextSort = this.normalizeFilterSort(
      { kind: "value", col: sortCol, order },
      normalized,
    );
    const sortStateChanged = this.filterMatchesBounds(sheet.filters, normalized) && !this.filterSortsEqual(
      this.getFilterSortForBounds(sheet.filters, normalized),
      nextSort,
    );

    const rowIndexes = this.getSortableRowIndexes(normalized);
    const collator = new Intl.Collator(this.locale, {
      numeric: true,
      sensitivity: "base",
    });
    const sortedRows = [...rowIndexes].sort((left, right) => {
      const comparison = this.compareCellsForSort(
        sheet.cells[cellKey(left, sortCol)]?.value ?? null,
        sheet.cells[cellKey(right, sortCol)]?.value ?? null,
        order,
        collator,
      );
      return comparison !== 0 ? comparison : left - right;
    });

    if (rowIndexes.every((row, index) => row === sortedRows[index])) {
      if (!sortStateChanged) {
        return false;
      }
      this.updateFilterSort(sheetId, normalized, nextSort);
      return true;
    }

    this.reorderRangeRows(sheetId, normalized, rowIndexes, sortedRows);
    this.updateFilterSort(sheetId, normalized, nextSort);

    return true;
  }

  sortRangeByColor(
    sheetId: string,
    bounds: RectBounds,
    sortCol: number,
    target: WorksheetColorTarget,
    color?: string,
  ): boolean {
    const sheet = this.state.sheets[sheetId];
    if (!sheet) return false;

    const normalized = normalizeBounds(bounds);
    if (!this.canSortRange(sheetId, sheet, normalized, sortCol)) {
      return false;
    }

    const nextSort = this.normalizeFilterSort(
      { kind: "color", col: sortCol, target, ...(color ? { color } : {}) },
      normalized,
    );
    const normalizedColor = nextSort?.kind === "color" ? normalizeWorksheetColor(nextSort.color) : normalizeWorksheetColor(color);
    const sortStateChanged = this.filterMatchesBounds(sheet.filters, normalized) && !this.filterSortsEqual(
      this.getFilterSortForBounds(sheet.filters, normalized),
      nextSort,
    );
    const rowIndexes = this.getSortableRowIndexes(normalized);
    const sortedRows = [...rowIndexes].sort((left, right) => {
      const leftMatches = getCellColorValue(sheet.cells[cellKey(left, sortCol)], target) === normalizedColor;
      const rightMatches = getCellColorValue(sheet.cells[cellKey(right, sortCol)], target) === normalizedColor;
      if (leftMatches === rightMatches) {
        return left - right;
      }
      return leftMatches ? -1 : 1;
    });

    if (rowIndexes.every((row, index) => row === sortedRows[index])) {
      if (!sortStateChanged) {
        return false;
      }
      this.updateFilterSort(sheetId, normalized, nextSort);
      return true;
    }

    this.reorderRangeRows(sheetId, normalized, rowIndexes, sortedRows);
    this.updateFilterSort(sheetId, normalized, nextSort);

    return true;
  }

  reapplyRangeFilters(sheetId: string): boolean {
    const sheet = this.state.sheets[sheetId];
    if (!sheet?.filters) return false;

    const nextFilteredRows = this.evaluateFilterRegionsForSheet(sheet);
    if (this.axisMapsEqual(sheet.filteredRows, nextFilteredRows)) {
      return false;
    }

    this.updateDocument((document) => {
      const targetSheet = document.sheets[sheetId];
      if (!targetSheet) return;
      targetSheet.filteredRows = nextFilteredRows;
    }, { reapplyFilters: false });

    return true;
  }

  reapplyFilterTarget(target: WorksheetFilterTarget): boolean {
    if (target.kind === "range") {
      return this.reapplyRangeFilters(target.sheetId);
    }

    const table = this.resolveTableTarget(target);
    if (!table?.filter) return false;

    const sheet = this.state.sheets[table.sheetId];
    if (!sheet) return false;

    const nextFilteredRows = this.evaluateFilterRegionsForSheet(sheet);
    if (this.axisMapsEqual(sheet.filteredRows, nextFilteredRows)) {
      return false;
    }

    this.updateDocument((document) => {
      const targetSheet = document.sheets[table.sheetId];
      if (!targetSheet) return;
      targetSheet.filteredRows = nextFilteredRows;
    }, { reapplyFilters: false });

    return true;
  }

  private applyTableFilter(
    target: Extract<WorksheetFilterTarget, { kind: "table" }>,
    criteria: Record<number, WorksheetFilterCriterion>,
  ): boolean {
    const table = this.resolveTableTarget(target);
    if (!table) return false;
    if (!this.isTableAutoFilterAvailable(table)) return false;

    const bounds = getSpreadsheetTableFilterBounds(table);
    const nextFilter: WorksheetFilter = {
      range: boundsToRegion(bounds),
      criteria: this.normalizeFilterCriteria(criteria, bounds),
      sort: this.normalizeFilterSort(table.filter?.sort, bounds),
    };
    if (this.filtersEqual(this.getTableWorksheetFilter(table), nextFilter)) {
      return false;
    }

    this.updateDocument((document) => {
      const targetTable = document.tables[target.tableId];
      if (!targetTable || targetTable.sheetId !== target.sheetId) return;

      this.setTableFilterFromWorksheetFilter(targetTable, nextFilter);
      const targetSheet = document.sheets[targetTable.sheetId];
      if (!targetSheet) return;
      targetSheet.filteredRows = this.evaluateFilterRegionsForSheet(targetSheet, document.tables);
    }, { reapplyFilters: false });

    return true;
  }

  private clearTableFilter(
    target: Extract<WorksheetFilterTarget, { kind: "table" }>,
  ): boolean {
    const table = this.resolveTableTarget(target);
    if (!table?.filter) return false;

    this.updateDocument((document) => {
      const targetTable = document.tables[target.tableId];
      if (!targetTable || targetTable.sheetId !== target.sheetId) return;

      delete targetTable.filter;
      const targetSheet = document.sheets[targetTable.sheetId];
      if (!targetSheet) return;
      targetSheet.filteredRows = this.evaluateFilterRegionsForSheet(targetSheet, document.tables);
    }, { reapplyFilters: false });

    return true;
  }

  private sortTableByColumn(
    target: Extract<WorksheetFilterTarget, { kind: "table" }>,
    sortCol: number,
    order: "asc" | "desc" = "asc",
  ): boolean {
    const table = this.resolveTableTarget(target);
    if (!table) return false;

    const bounds = getSpreadsheetTableBounds(table);
    return this.sortTableByValueKeys(target, [{
      columnIndex: sortCol - bounds.topLeft.col,
      order,
    }]) !== null;
  }

  private sortTableByValueKeys(
    target: Extract<WorksheetFilterTarget, { kind: "table" }>,
    sortKeys: readonly SpreadsheetTableSortKey[],
  ): SpreadsheetTableSortResult | null {
    const table = this.resolveTableTarget(target);
    const sheet = table ? this.state.sheets[table.sheetId] : undefined;
    if (!table || !sheet) return null;
    if (!this.isTableAutoFilterAvailable(table)) return null;

    const normalized = getSpreadsheetTableFilterBounds(table);
    const normalizedKeys = this.normalizeTableSortKeys(table, sortKeys);
    if (normalizedKeys.length === 0) return null;

    const firstSortCol = normalized.topLeft.col + normalizedKeys[0]!.columnIndex;
    if (!this.canSortRange(table.sheetId, sheet, normalized, firstSortCol)) {
      return null;
    }
    if (
      normalizedKeys.some((key) => {
        const col = normalized.topLeft.col + key.columnIndex;
        return col < normalized.topLeft.col || col > normalized.bottomRight.col;
      })
    ) {
      return null;
    }

    const nextSort = this.normalizeFilterSort(
      { kind: "value", col: firstSortCol, order: normalizedKeys[0]!.order },
      normalized,
    );
    if (!nextSort) return null;

    const sortStateChanged = !this.filterSortsEqual(table.filter?.sort, nextSort);
    const rowIndexes = this.getSortableRowIndexes(normalized);
    const collator = new Intl.Collator(this.locale, {
      numeric: true,
      sensitivity: "base",
    });
    const sortedRows = [...rowIndexes].sort((left, right) => {
      for (const key of normalizedKeys) {
        const sortCol = normalized.topLeft.col + key.columnIndex;
        const comparison = this.compareCellsForSort(
          sheet.cells[cellKey(left, sortCol)]?.value ?? null,
          sheet.cells[cellKey(right, sortCol)]?.value ?? null,
          key.order,
          collator,
        );
        if (comparison !== 0) return comparison;
      }
      return left - right;
    });

    const rowOrderChanged = !rowIndexes.every((row, index) => row === sortedRows[index]);
    if (!rowOrderChanged && !sortStateChanged) {
      return null;
    }

    if (rowOrderChanged) {
      this.reorderRangeRows(table.sheetId, normalized, rowIndexes, sortedRows);
    }
    if (sortStateChanged) {
      this.updateTableFilterSort(target, nextSort);
    }

    const updatedTable = this.getTable(table.id);
    return updatedTable
      ? {
          table: updatedTable,
          sortKeys: normalizedKeys,
          rowOrderChanged,
          sortStateChanged,
        }
      : null;
  }

  private sortTableByColor(
    filterTarget: Extract<WorksheetFilterTarget, { kind: "table" }>,
    sortCol: number,
    target: WorksheetColorTarget,
    color?: string,
  ): boolean {
    const table = this.resolveTableTarget(filterTarget);
    const sheet = table ? this.state.sheets[table.sheetId] : undefined;
    if (!table || !sheet) return false;
    if (!this.isTableAutoFilterAvailable(table)) return false;

    const normalized = getSpreadsheetTableFilterBounds(table);
    if (!this.canSortRange(table.sheetId, sheet, normalized, sortCol)) {
      return false;
    }

    const nextSort = this.normalizeFilterSort(
      { kind: "color", col: sortCol, target, ...(color ? { color } : {}) },
      normalized,
    );
    if (!nextSort) return false;

    const normalizedColor = nextSort.kind === "color"
      ? normalizeWorksheetColor(nextSort.color)
      : normalizeWorksheetColor(color);
    const sortStateChanged = !this.filterSortsEqual(table.filter?.sort, nextSort);
    const rowIndexes = this.getSortableRowIndexes(normalized);
    const sortedRows = [...rowIndexes].sort((left, right) => {
      const leftMatches = getCellColorValue(sheet.cells[cellKey(left, sortCol)], target) === normalizedColor;
      const rightMatches = getCellColorValue(sheet.cells[cellKey(right, sortCol)], target) === normalizedColor;
      if (leftMatches === rightMatches) {
        return left - right;
      }
      return leftMatches ? -1 : 1;
    });

    if (rowIndexes.every((row, index) => row === sortedRows[index])) {
      if (!sortStateChanged) {
        return false;
      }
      this.updateTableFilterSort(filterTarget, nextSort);
      return true;
    }

    this.reorderRangeRows(table.sheetId, normalized, rowIndexes, sortedRows);
    this.updateTableFilterSort(filterTarget, nextSort);
    return true;
  }

  isColumnHidden(sheetId: string, col: number): boolean {
    return !!this.state.sheets[sheetId]?.hiddenColumns?.[col];
  }

  insertRows(sheetId: string, startRow: number, count: number = 1): boolean {
    const sheet = this.state.sheets[sheetId];
    const normalizedCount = this.normalizeStructuralCount(count);
    if (!sheet || normalizedCount === null) return false;
    return this.applyRowStructuralEdit(sheetId, startRow, normalizedCount, "insert");
  }

  deleteRows(sheetId: string, startRow: number, count: number = 1): boolean {
    const sheet = this.state.sheets[sheetId];
    const normalizedCount = this.normalizeStructuralCount(count);
    if (!sheet || normalizedCount === null) return false;
    return this.applyRowStructuralEdit(sheetId, startRow, normalizedCount, "delete");
  }

  insertColumns(sheetId: string, startCol: number, count: number = 1): boolean {
    const sheet = this.state.sheets[sheetId];
    const normalizedCount = this.normalizeStructuralCount(count);
    if (!sheet || normalizedCount === null) return false;
    return this.applyColumnStructuralEdit(sheetId, startCol, normalizedCount, "insert");
  }

  deleteColumns(sheetId: string, startCol: number, count: number = 1): boolean {
    const sheet = this.state.sheets[sheetId];
    const normalizedCount = this.normalizeStructuralCount(count);
    if (!sheet || normalizedCount === null) return false;
    return this.applyColumnStructuralEdit(sheetId, startCol, normalizedCount, "delete");
  }

  /**
   * Returns a worksheet by id.
   */
  getSheet(sheetId: string): Worksheet | undefined {
    return this.state.sheets[sheetId];
  }

  getResolvedCoord(sheetId: string, coord: CellCoord): CellCoord {
    const sheet = this.state.sheets[sheetId];
    return this.resolveSheetCoord(sheet, coord);
  }

  getMergeInfo(sheetId: string, coord: CellCoord) {
    return lookupMergeInfo(this.state.sheets[sheetId], coord);
  }

  getExpandedBounds(sheetId: string, bounds: RectBounds): RectBounds {
    return expandBoundsToMergedRegions(this.state.sheets[sheetId], normalizeBounds(bounds));
  }

  getCurrentRegion(sheetId: string, coord: CellCoord): RectBounds | null {
    return getWorksheetCurrentRegion(
      this.state.sheets[sheetId],
      coord,
      this.state.config,
    );
  }

  getUsedRange(sheetId: string): RectBounds | null {
    return getWorksheetUsedRange(this.state.sheets[sheetId], this.state.config);
  }

  getLastUsedCell(sheetId: string): CellCoord | null {
    return getWorksheetLastUsedCell(this.state.sheets[sheetId], this.state.config);
  }

  findCellsByKind(
    sheetId: string,
    bounds: RectBounds,
    kind: SpreadsheetSpecialCellKind,
    options?: SpreadsheetSpecialCellOptions,
  ): SelectionRange[] {
    return findWorksheetCellsByKind(
      this.state.sheets[sheetId],
      normalizeBounds(bounds),
      this.state.config,
      kind,
      options,
    );
  }

  findVisibleCells(sheetId: string, bounds: RectBounds): SelectionRange[] {
    return findWorksheetVisibleCells(
      this.state.sheets[sheetId],
      normalizeBounds(bounds),
      this.state.config,
    );
  }

  /**
   * Returns resolved cell data, including values from generated PivotTable regions.
   */
  getCellData(sheetId: string, row: number, col: number): CellData | undefined {
    return (
      this.getPivotGeneratedCellData(sheetId, row, col)
      ?? this.state.sheets[sheetId]?.cells[cellKey(row, col)]
    );
  }

  private getPivotGeneratedCellData(
    sheetId: string,
    row: number,
    col: number,
  ): CellData | undefined {
    const match = this.findPivotGeneratedCell(sheetId, row, col);
    if (!match) return undefined;

    const storedCell = this.state.sheets[sheetId]?.cells[cellKey(row, col)];
    if (
      storedCell
      && (
        storedCell.input.trim() !== ""
        || storedCell.value !== null
        || storedCell.spill !== undefined
      )
    ) {
      return undefined;
    }

    const format = cloneCellFormat(storedCell?.format);
    return {
      input: "",
      value: clonePivotCellValue(match.cell.value),
      ...(format ? { format } : {}),
    };
  }

  private findPivotGeneratedCell(
    sheetId: string,
    row: number,
    col: number,
  ): PivotGeneratedCellMatch | null {
    for (const [pivotTableId, resultState] of this.pivotResultStates) {
      const { layout, region } = resultState;
      if (!layout || !region || region.sheetId !== sheetId) continue;
      if (
        row < region.range.start.row
        || row > region.range.end.row
        || col < region.range.start.col
        || col > region.range.end.col
      ) {
        continue;
      }

      const rowOffset = row - region.anchor.row;
      const colOffset = col - region.anchor.col;
      const cell = layout.cells[rowOffset * layout.width + colOffset];
      if (!cell) continue;
      return {
        pivotTableId,
        cell,
        region,
      };
    }
    return null;
  }

  private hasPivotGeneratedRegionIntersection(
    sheetId: string,
    bounds: RectBounds,
  ): boolean {
    const normalized = normalizeBounds(bounds);
    for (const resultState of this.pivotResultStates.values()) {
      const region = resultState.region;
      if (!region || region.sheetId !== sheetId) continue;
      if (doBoundsIntersect(normalized, normalizeBounds(region.range))) {
        return true;
      }
    }
    return false;
  }

  private rejectProtectedPivotCellWrites(
    targets: Iterable<Pick<CellWriteBase, "sheetId" | "row" | "col">>,
  ): CellWriteResult | null {
    for (const target of targets) {
      const match = this.findPivotGeneratedCell(
        target.sheetId,
        target.row,
        target.col,
      );
      if (!match) continue;
      return {
        ok: false,
        error: {
          code: "protectedPivotTableRegion",
          message: "PivotTable result cells cannot be edited directly.",
          pivotTableId: match.pivotTableId,
          sheetId: target.sheetId,
          coord: { row: target.row, col: target.col },
          range: {
            start: { ...match.region.range.start },
            end: { ...match.region.range.end },
          },
        },
      };
    }
    return null;
  }

  getNamedRange(name: string): NamedRange | undefined {
    const namedRange = this.state.namedRanges[normalizeNamedRangeKey(name)];
    return namedRange
      ? {
          ...namedRange,
          start: { ...namedRange.start },
          end: { ...namedRange.end },
        }
      : undefined;
  }

  getNamedRanges(): Record<string, NamedRange> {
    const result: Record<string, NamedRange> = {};
    for (const [key, namedRange] of Object.entries(this.state.namedRanges)) {
      result[key] = {
        ...namedRange,
        start: { ...namedRange.start },
        end: { ...namedRange.end },
      };
    }
    return result;
  }

  resolveGoToTarget(input: string, activeSheetId: string = this.state.sheetOrder[0]): SpreadsheetGoToResult {
    return resolveSpreadsheetGoToTarget(input, this.state, activeSheetId);
  }

  findCells(options: SpreadsheetFindOptions): SpreadsheetFindMatch[] {
    return findSpreadsheetCells(this.state, options, {
      locale: this.locale,
      dateOrderPreference: this.dateOrderPreference,
      decimalSeparator: this.decimalSeparator,
      thousandsSeparator: this.thousandsSeparator,
      functionLanguage: this.functionLanguage,
      functionRegistry: this.formulaFunctionRegistry,
    });
  }

  findNextCell(options: SpreadsheetFindOptions): SpreadsheetFindNextResult {
    return findNextSpreadsheetCell(this.state, options, {
      locale: this.locale,
      dateOrderPreference: this.dateOrderPreference,
      decimalSeparator: this.decimalSeparator,
      thousandsSeparator: this.thousandsSeparator,
      functionLanguage: this.functionLanguage,
      functionRegistry: this.formulaFunctionRegistry,
    });
  }

  private notify(): void {
    for (const fn of this.listeners) fn();
  }

  private normalizeStructuralCount(count: number): number | null {
    if (!Number.isFinite(count)) return null;
    return Math.max(1, Math.floor(count));
  }

  private normalizeFreezePaneCount(count: number, limit: number): number {
    if (!Number.isFinite(count)) return 0;
    return Math.max(0, Math.min(Math.floor(count), Math.max(0, limit - 1)));
  }

  private applyRowStructuralEdit(
    sheetId: string,
    startRow: number,
    count: number,
    kind: RowStructuralEditKind,
    tableOverride?: RowStructuralTableOverride,
  ): boolean {
    const sheet = this.state.sheets[sheetId];
    const rowCount = this.state.config.rows;
    if (!sheet || startRow < 0 || startRow >= rowCount) return false;

    const edit: StructuralEdit = {
      axis: "row",
      kind,
      start: startRow,
      count,
      limit: rowCount,
      targetSheetId: sheetId,
      targetSheetName: sheet.name,
    };
    if (!this.canApplyPivotStructuralEdit(edit)) return false;
    const nextTables = this.transformTablesForRowStructuralEdit(
      this.state.tables,
      edit,
      tableOverride,
    );
    if (this.tablesOverlap(nextTables)) return false;
    const nextPivotSources = this.transformPivotSourcesForStructuralEdit(
      this.state.pivotSources,
      this.state.tables,
      nextTables,
      edit,
    );
    if (this.invalidatesPivotSourceBindings(nextPivotSources, nextTables)) return false;
    const nextPivotTables = this.transformPivotTablesForStructuralEdit(
      this.state.pivotTables,
      edit,
    );
    const nextPivotResultStates = this.transformPivotResultStatesForStructuralEdit(
      nextPivotTables,
      edit,
    );

    this.updateDocument((document) => {
      const transformed = applyStructuralEditToWorkbook(
        document.sheets,
        document.namedRanges,
        edit,
        {
          rows: document.config.rows,
          cols: document.config.cols,
          locale: this.locale,
          numeric: this.numericBackend,
          dateOrderPreference: this.dateOrderPreference,
          decimalSeparator: this.decimalSeparator,
          thousandsSeparator: this.thousandsSeparator,
          functionLanguage: this.functionLanguage,
          functionRegistry: this.formulaFunctionRegistry,
          sheetObjects: document.sheetObjects,
        },
      );
      document.sheets = transformed.sheets;
      document.namedRanges = transformed.namedRanges;
      document.sheetObjects = transformed.sheetObjects;
      document.tables = this.transformTablesForRowStructuralEdit(
        document.tables,
        edit,
        tableOverride,
      );
      document.pivotSources = nextPivotSources;
      document.pivotTables = nextPivotTables;
      this.pivotResultStates = nextPivotResultStates;
      for (const table of Object.values(document.tables)) {
        if (table.sheetId !== sheetId) continue;
        this.refreshTableCalculatedColumnFormulasFromBody(document, table);
        this.applyTableCalculatedColumnCells(document, table);
        if (table.showTotals) {
          this.applyTableTotalRowCells(document, table);
        }
      }
      this.rebuildFormulaPlan(document);
    }, { formulaPlan: "preserve" });

    return true;
  }

  private applyColumnStructuralEdit(
    sheetId: string,
    startCol: number,
    count: number,
    kind: RowStructuralEditKind,
    tableOverride?: ColumnStructuralTableOverride,
  ): boolean {
    const sheet = this.state.sheets[sheetId];
    const colCount = this.state.config.cols;
    if (!sheet || startCol < 0 || startCol >= colCount) return false;

    const edit: StructuralEdit = {
      axis: "column",
      kind,
      start: startCol,
      count,
      limit: colCount,
      targetSheetId: sheetId,
      targetSheetName: sheet.name,
    };
    if (!this.canApplyPivotStructuralEdit(edit)) return false;
    const nextTables = this.transformTablesForColumnStructuralEdit(
      this.state.tables,
      this.state.sheets,
      edit,
      tableOverride,
    );
    if (this.tablesOverlap(nextTables)) return false;
    const nextPivotSources = this.transformPivotSourcesForStructuralEdit(
      this.state.pivotSources,
      this.state.tables,
      nextTables,
      edit,
    );
    if (this.invalidatesPivotSourceBindings(nextPivotSources, nextTables)) return false;
    const nextPivotTables = this.transformPivotTablesForStructuralEdit(
      this.state.pivotTables,
      edit,
    );
    const nextPivotResultStates = this.transformPivotResultStatesForStructuralEdit(
      nextPivotTables,
      edit,
    );
    const deletedColumnInvalidations = this.getDeletedTableColumnInvalidationsForColumnStructuralEdit(
      this.state.tables,
      edit,
    );

    this.updateDocument((document) => {
      const transformed = applyStructuralEditToWorkbook(
        document.sheets,
        document.namedRanges,
        edit,
        {
          rows: document.config.rows,
          cols: document.config.cols,
          locale: this.locale,
          numeric: this.numericBackend,
          dateOrderPreference: this.dateOrderPreference,
          decimalSeparator: this.decimalSeparator,
          thousandsSeparator: this.thousandsSeparator,
          functionLanguage: this.functionLanguage,
          functionRegistry: this.formulaFunctionRegistry,
          sheetObjects: document.sheetObjects,
        },
      );
      document.sheets = transformed.sheets;
      document.namedRanges = transformed.namedRanges;
      document.sheetObjects = transformed.sheetObjects;
      document.tables = this.transformTablesForColumnStructuralEdit(
        document.tables,
        document.sheets,
        edit,
        tableOverride,
      );
      document.pivotSources = nextPivotSources;
      document.pivotTables = nextPivotTables;
      this.pivotResultStates = nextPivotResultStates;
      this.rewriteDeletedTableColumnReferences(document, deletedColumnInvalidations);
      for (const table of Object.values(document.tables)) {
        if (table.sheetId !== sheetId) continue;
        this.ensureTableHeaderCells(document, table);
        this.refreshTableCalculatedColumnFormulasFromBody(document, table);
        this.applyTableCalculatedColumnCells(document, table);
        if (table.showTotals) {
          this.applyTableTotalRowCells(document, table);
        }
      }
      this.rebuildFormulaPlan(document);
    }, { formulaPlan: "preserve" });

    return true;
  }

  private canApplyPivotStructuralEdit(edit: StructuralEdit): boolean {
    for (const pivotTable of Object.values(this.state.pivotTables)) {
      if (pivotTable.sheetId !== edit.targetSheetId) continue;

      const resultState = this.pivotResultStates.get(pivotTable.id);
      const region = resultState?.region;
      const start = edit.axis === "row"
        ? (region?.range.start.row ?? pivotTable.anchor.row)
        : (region?.range.start.col ?? pivotTable.anchor.col);
      const end = edit.axis === "row"
        ? (region?.range.end.row ?? pivotTable.anchor.row)
        : (region?.range.end.col ?? pivotTable.anchor.col);

      if (edit.kind === "insert") {
        if (edit.start > start && edit.start <= end) {
          return false;
        }
      } else {
        const deleteEnd = edit.start + edit.count - 1;
        if (edit.start <= end && deleteEnd >= start) {
          return false;
        }
      }

      const nextStart = edit.axis === "row"
        ? this.transformStructuralRowIndex(start, edit)
        : this.transformStructuralColumnIndex(start, edit);
      const nextEnd = edit.axis === "row"
        ? this.transformStructuralRowIndex(end, edit)
        : this.transformStructuralColumnIndex(end, edit);
      if (nextStart === null || nextEnd === null) {
        return false;
      }
    }
    return true;
  }

  private transformPivotTablesForStructuralEdit(
    pivotTables: Record<PivotTableId, SpreadsheetPivotTable>,
    edit: StructuralEdit,
  ): Record<PivotTableId, SpreadsheetPivotTable> {
    const nextPivotTables: Record<PivotTableId, SpreadsheetPivotTable> = {};
    for (const pivotTable of Object.values(pivotTables)) {
      const nextPivotTable = cloneSpreadsheetPivotTable(pivotTable);
      if (pivotTable.sheetId === edit.targetSheetId) {
        const currentIndex = edit.axis === "row"
          ? pivotTable.anchor.row
          : pivotTable.anchor.col;
        const nextIndex = edit.axis === "row"
          ? this.transformStructuralRowIndex(currentIndex, edit)
          : this.transformStructuralColumnIndex(currentIndex, edit);
        if (nextIndex === null) continue;
        nextPivotTable.anchor = edit.axis === "row"
          ? { row: nextIndex, col: pivotTable.anchor.col }
          : { row: pivotTable.anchor.row, col: nextIndex };
      }
      nextPivotTables[nextPivotTable.id] = nextPivotTable;
    }
    return nextPivotTables;
  }

  private transformPivotResultStatesForStructuralEdit(
    pivotTables: Record<PivotTableId, SpreadsheetPivotTable>,
    edit: StructuralEdit,
  ): Map<PivotTableId, PivotTableResultState> {
    const nextStates = new Map<PivotTableId, PivotTableResultState>();
    for (const pivotTable of Object.values(pivotTables)) {
      const previous = this.pivotResultStates.get(pivotTable.id);
      if (!previous) continue;

      const next = clonePivotTableResultState(previous);
      if (
        pivotTable.sheetId === edit.targetSheetId
        && next.layout
        && next.region
      ) {
        next.region = createPivotGeneratedRegion(
          pivotTable.sheetId,
          pivotTable.anchor,
          next.layout,
        );
        if (
          next.lastRefreshError
          && this.isPivotPlacementError(next.lastRefreshError)
        ) {
          delete next.lastRefreshError;
        }
      }
      nextStates.set(pivotTable.id, next);
    }
    return nextStates;
  }

  private transformPivotSourcesForStructuralEdit(
    pivotSources: Record<PivotSourceId, PivotSource>,
    currentTables: Record<string, SpreadsheetTable>,
    nextTables: Record<string, SpreadsheetTable>,
    edit: StructuralEdit,
  ): Record<PivotSourceId, PivotSource> {
    const nextSources: Record<PivotSourceId, PivotSource> = {};
    for (const source of Object.values(pivotSources)) {
      if (source.kind === "table") {
        const currentTable = currentTables[source.tableId];
        if (
          currentTable?.sheetId === edit.targetSheetId
          && !nextTables[source.tableId]
        ) {
          continue;
        }
        nextSources[source.id] = clonePivotSource(source);
        continue;
      }

      if (source.sheetId !== edit.targetSheetId) {
        nextSources[source.id] = clonePivotSource(source);
        continue;
      }

      const transformed = this.transformPivotRangeSourceForStructuralEdit(
        source,
        edit,
      );
      if (transformed) {
        nextSources[source.id] = transformed;
      }
    }
    return nextSources;
  }

  private transformPivotRangeSourceForStructuralEdit(
    source: PivotRangeSource,
    edit: StructuralEdit,
  ): PivotRangeSource | null {
    const bounds = normalizeBounds(source.range);
    if (edit.axis === "row") {
      const rows = this.projectStructuralRowRange(
        bounds.topLeft.row,
        bounds.bottomRight.row,
        edit,
      );
      if (!rows) return null;
      return {
        ...source,
        range: boundsToCellRange({
          topLeft: { row: rows.start, col: bounds.topLeft.col },
          bottomRight: { row: rows.end, col: bounds.bottomRight.col },
        }, source.range.sheet),
        fieldIds: [...source.fieldIds],
      };
    }

    const columns = this.projectStructuralColumnRange(
      bounds.topLeft.col,
      bounds.bottomRight.col,
      edit,
    );
    if (!columns) return null;

    const projectedFieldIds = new Map<number, string>();
    source.fieldIds.forEach((fieldId, index) => {
      const currentCol = bounds.topLeft.col + index;
      const nextCol = this.transformStructuralColumnIndex(currentCol, edit);
      if (nextCol !== null) {
        projectedFieldIds.set(nextCol, fieldId);
      }
    });
    const usedFieldIds = new Set(source.fieldIds);
    const fieldIds: string[] = [];
    for (let col = columns.start; col <= columns.end; col += 1) {
      const existingFieldId = projectedFieldIds.get(col);
      if (existingFieldId) {
        fieldIds.push(existingFieldId);
        continue;
      }
      const fieldId = this.nextPivotRangeFieldId(source.id, usedFieldIds);
      usedFieldIds.add(fieldId);
      fieldIds.push(fieldId);
    }

    return {
      ...source,
      range: boundsToCellRange({
        topLeft: { row: bounds.topLeft.row, col: columns.start },
        bottomRight: { row: bounds.bottomRight.row, col: columns.end },
      }, source.range.sheet),
      fieldIds,
    };
  }

  private nextPivotRangeFieldId(
    sourceId: PivotSourceId,
    usedFieldIds: ReadonlySet<string>,
  ): string {
    let index = 1;
    while (usedFieldIds.has(`${sourceId}:field:${index}`)) {
      index += 1;
    }
    return `${sourceId}:field:${index}`;
  }

  private invalidatesPivotSourceBindings(
    nextPivotSources: Record<PivotSourceId, PivotSource>,
    nextTables: Record<string, SpreadsheetTable>,
  ): boolean {
    return Object.values(this.state.pivotTables).some((pivotTable) => {
      const source = nextPivotSources[pivotTable.sourceId];
      if (!source) return true;

      const availableFieldIds = new Set(
        source.kind === "range"
          ? source.fieldIds
          : nextTables[source.tableId]?.columns.map((column) => column.id) ?? [],
      );
      const usedFieldIds = [
        ...pivotTable.definition.rowFieldIds,
        ...pivotTable.definition.columnFieldIds,
        ...pivotTable.definition.filters.map((filter) => filter.fieldId),
        ...pivotTable.definition.measures.map((measure) => measure.sourceFieldId),
      ];
      return usedFieldIds.some((fieldId) => !availableFieldIds.has(fieldId));
    });
  }

  private transformTablesForRowStructuralEdit(
    tables: Record<string, SpreadsheetTable>,
    edit: StructuralEdit,
    tableOverride?: RowStructuralTableOverride,
  ): Record<string, SpreadsheetTable> {
    const nextTables: Record<string, SpreadsheetTable> = {};
    for (const table of Object.values(tables)) {
      if (table.sheetId !== edit.targetSheetId) {
        nextTables[table.id] = this.cloneTable(table);
        continue;
      }

      const currentBounds = getSpreadsheetTableBounds(table);
      const overrideBounds = tableOverride?.tableId === table.id
        ? tableOverride.bounds
        : null;
      const nextBounds = overrideBounds
        ?? this.transformTableBoundsForRowStructuralEdit(currentBounds, edit);
      const normalizedBounds = nextBounds
        ? this.normalizeTableBounds(nextBounds.topLeft, nextBounds.bottomRight)
        : null;
      if (!normalizedBounds) continue;

      const nextTable = this.cloneTable(table);
      nextTable.range = boundsToCellRange(normalizedBounds, table.range.sheet);
      if (!overrideBounds) {
        if (table.hasHeaders) {
          const nextHeaderRow = this.transformStructuralRowIndex(
            currentBounds.topLeft.row,
            edit,
          );
          nextTable.hasHeaders = nextHeaderRow !== null
            && nextHeaderRow === normalizedBounds.topLeft.row;
        }
        if (table.showTotals) {
          const nextTotalRow = this.transformStructuralRowIndex(
            currentBounds.bottomRight.row,
            edit,
          );
          if (nextTotalRow === null || nextTotalRow !== normalizedBounds.bottomRight.row) {
            delete nextTable.showTotals;
          }
        }
      }
      nextTable.columns = nextTable.columns.map((column, columnIndex) => {
        const overrides = this.transformCalculatedFormulaOverridesForRowStructuralEdit(
          nextTable,
          columnIndex,
          column.calculatedFormulaOverrides,
          edit,
        );
        const nextColumn = { ...column };
        delete nextColumn.calculatedFormulaOverrides;
        if (overrides) {
          nextColumn.calculatedFormulaOverrides = overrides;
        }
        return nextColumn;
      });
      nextTables[table.id] = nextTable;
    }
    return nextTables;
  }

  private transformCalculatedFormulaOverridesForRowStructuralEdit(
    table: SpreadsheetTable,
    columnIndex: number,
    overrides: SpreadsheetTableColumn["calculatedFormulaOverrides"],
    edit: StructuralEdit,
  ): SpreadsheetTableColumn["calculatedFormulaOverrides"] {
    if (!overrides) return undefined;

    const columnBounds = getSpreadsheetTableColumnDataBodyBounds(table, columnIndex);
    if (!columnBounds) return undefined;

    const nextOverrides: Record<number, true> = {};
    for (const [rowKey, enabled] of Object.entries(overrides)) {
      if (!enabled) continue;

      const row = Number(rowKey);
      if (!Number.isInteger(row)) continue;

      const nextRow = this.transformStructuralRowIndex(row, edit);
      if (
        nextRow === null
        || nextRow < columnBounds.topLeft.row
        || nextRow > columnBounds.bottomRight.row
      ) {
        continue;
      }
      nextOverrides[nextRow] = true;
    }

    return Object.keys(nextOverrides).length > 0 ? nextOverrides : undefined;
  }

  private transformTableBoundsForRowStructuralEdit(
    bounds: RectBounds,
    edit: StructuralEdit,
  ): RectBounds | null {
    const nextRows = this.projectStructuralRowRange(
      bounds.topLeft.row,
      bounds.bottomRight.row,
      edit,
    );
    if (!nextRows) return null;

    return {
      topLeft: {
        row: nextRows.start,
        col: bounds.topLeft.col,
      },
      bottomRight: {
        row: nextRows.end,
        col: bounds.bottomRight.col,
      },
    };
  }

  private transformStructuralRowIndex(index: number, edit: StructuralEdit): number | null {
    if (edit.kind === "insert") {
      if (index < edit.start) return index;
      const nextIndex = index + edit.count;
      return nextIndex < edit.limit ? nextIndex : null;
    }

    const deleteEnd = edit.start + edit.count - 1;
    if (index < edit.start) return index;
    if (index <= deleteEnd) return null;
    return index - edit.count;
  }

  private projectStructuralRowRange(
    start: number,
    end: number,
    edit: StructuralEdit,
  ): { start: number; end: number } | null {
    const min = Math.min(start, end);
    const max = Math.max(start, end);
    const survivors: number[] = [];

    for (let row = min; row <= max; row += 1) {
      const transformed = this.transformStructuralRowIndex(row, edit);
      if (transformed !== null) {
        survivors.push(transformed);
      }
    }
    if (survivors.length === 0) return null;

    return start <= end
      ? {
          start: survivors[0]!,
          end: survivors[survivors.length - 1]!,
        }
      : {
          start: survivors[survivors.length - 1]!,
          end: survivors[0]!,
        };
  }

  private transformTablesForColumnStructuralEdit(
    tables: Record<string, SpreadsheetTable>,
    sheets: Record<string, Worksheet>,
    edit: StructuralEdit,
    tableOverride?: ColumnStructuralTableOverride,
  ): Record<string, SpreadsheetTable> {
    const nextTables: Record<string, SpreadsheetTable> = {};
    for (const table of Object.values(tables)) {
      if (table.sheetId !== edit.targetSheetId) {
        nextTables[table.id] = this.cloneTable(table);
        continue;
      }

      const currentBounds = getSpreadsheetTableBounds(table);
      const overrideBounds = tableOverride?.tableId === table.id
        ? tableOverride.bounds
        : null;
      const nextBounds = overrideBounds
        ?? this.transformTableBoundsForColumnStructuralEdit(currentBounds, edit);
      const normalizedBounds = nextBounds
        ? this.normalizeTableBounds(nextBounds.topLeft, nextBounds.bottomRight)
        : null;
      if (!normalizedBounds) continue;

      const sheet = sheets[table.sheetId];
      if (!sheet) continue;

      const nextTable = this.cloneTable(table);
      nextTable.range = boundsToCellRange(normalizedBounds, table.range.sheet);
      nextTable.columns = this.transformTableColumnsForColumnStructuralEdit(
        sheet,
        table,
        currentBounds,
        normalizedBounds,
        edit,
      );
      const filter = this.transformTableFilterForColumnStructuralEdit(
        table.filter,
        normalizedBounds,
        edit,
      );
      if (filter) {
        nextTable.filter = filter;
      } else {
        delete nextTable.filter;
      }
      nextTables[table.id] = nextTable;
    }
    return nextTables;
  }

  private transformTableColumnsForColumnStructuralEdit(
    sheet: Worksheet,
    table: SpreadsheetTable,
    currentBounds: RectBounds,
    nextBounds: RectBounds,
    edit: StructuralEdit,
  ): SpreadsheetTableColumn[] {
    const nextWidth = nextBounds.bottomRight.col - nextBounds.topLeft.col + 1;
    const projectedColumns: Array<SpreadsheetTableColumn | undefined> = Array.from({
      length: nextWidth,
    });

    for (let index = 0; index < table.columns.length; index += 1) {
      const column = table.columns[index];
      if (!column) continue;

      const currentCol = currentBounds.topLeft.col + index;
      const nextCol = this.transformStructuralColumnIndex(currentCol, edit);
      if (
        nextCol === null
        || nextCol < nextBounds.topLeft.col
        || nextCol > nextBounds.bottomRight.col
      ) {
        continue;
      }

      projectedColumns[nextCol - nextBounds.topLeft.col] = column;
    }

    const requestedNames = Array.from({ length: nextWidth }, (_, index) => {
      const projected = projectedColumns[index];
      if (projected) return projected.name;
      if (!table.hasHeaders) return undefined;

      const col = nextBounds.topLeft.col + index;
      return sheet.cells[cellKey(nextBounds.topLeft.row, col)]?.input;
    });
    const names = createSpreadsheetTableColumnNames(nextWidth, requestedNames);
    const usedIds = new Set(table.columns.map((column) => column.id));

    return names.map((name, index) => {
      const current = projectedColumns[index];
      if (current) {
        return {
          ...current,
          name,
          index,
          ...(current.calculatedFormula ? { calculatedFormula: current.calculatedFormula } : {}),
          ...withCalculatedFormulaOverrides(current.calculatedFormulaOverrides),
          ...(current.total ? { total: cloneTableColumnTotal(current.total) } : {}),
        };
      }

      const id = this.nextTableColumnId(usedIds);
      usedIds.add(id);
      return {
        id,
        name,
        index,
      };
    });
  }

  private transformTableFilterForColumnStructuralEdit(
    filter: SpreadsheetTableFilter | undefined,
    bounds: RectBounds,
    edit: StructuralEdit,
  ): SpreadsheetTableFilter | undefined {
    if (!filter) return undefined;

    const criteria = Object.fromEntries(
      Object.entries(filter.criteria).flatMap(([key, criterion]) => {
        const col = Number(key);
        if (!Number.isInteger(col)) return [];

        const nextCol = this.transformStructuralColumnIndex(col, edit);
        if (
          nextCol === null
          || nextCol < bounds.topLeft.col
          || nextCol > bounds.bottomRight.col
        ) {
          return [];
        }

        return [[nextCol, cloneFilterCriterion(criterion)]];
      }),
    ) as Record<number, WorksheetFilterCriterion>;

    let sort: WorksheetFilterSort | undefined;
    if (filter.sort) {
      const nextCol = this.transformStructuralColumnIndex(filter.sort.col, edit);
      if (
        nextCol !== null
        && nextCol >= bounds.topLeft.col
        && nextCol <= bounds.bottomRight.col
      ) {
        sort = { ...filter.sort, col: nextCol };
      }
    }

    if (Object.keys(criteria).length === 0 && !sort) {
      return undefined;
    }

    return {
      criteria,
      ...(sort ? { sort } : {}),
    };
  }

  private transformTableBoundsForColumnStructuralEdit(
    bounds: RectBounds,
    edit: StructuralEdit,
  ): RectBounds | null {
    const nextCols = this.projectStructuralColumnRange(
      bounds.topLeft.col,
      bounds.bottomRight.col,
      edit,
    );
    if (!nextCols) return null;

    return {
      topLeft: {
        row: bounds.topLeft.row,
        col: nextCols.start,
      },
      bottomRight: {
        row: bounds.bottomRight.row,
        col: nextCols.end,
      },
    };
  }

  private transformStructuralColumnIndex(index: number, edit: StructuralEdit): number | null {
    if (edit.kind === "insert") {
      if (index < edit.start) return index;
      const nextIndex = index + edit.count;
      return nextIndex < edit.limit ? nextIndex : null;
    }

    const deleteEnd = edit.start + edit.count - 1;
    if (index < edit.start) return index;
    if (index <= deleteEnd) return null;
    return index - edit.count;
  }

  private projectStructuralColumnRange(
    start: number,
    end: number,
    edit: StructuralEdit,
  ): { start: number; end: number } | null {
    const min = Math.min(start, end);
    const max = Math.max(start, end);
    const survivors: number[] = [];

    for (let col = min; col <= max; col += 1) {
      const transformed = this.transformStructuralColumnIndex(col, edit);
      if (transformed !== null) {
        survivors.push(transformed);
      }
    }
    if (survivors.length === 0) return null;

    return start <= end
      ? {
          start: survivors[0]!,
          end: survivors[survivors.length - 1]!,
        }
      : {
          start: survivors[survivors.length - 1]!,
          end: survivors[0]!,
        };
  }

  private nextTableColumnId(usedIds: Set<string>): string {
    let index = 1;
    while (usedIds.has(`column_${index}`)) {
      index += 1;
    }
    return `column_${index}`;
  }

  private getDeletedTableColumnInvalidationsForColumnStructuralEdit(
    tables: Record<string, SpreadsheetTable>,
    edit: StructuralEdit,
  ): DeletedTableColumnInvalidation[] {
    if (edit.kind !== "delete") return [];

    const deleteStart = edit.start;
    const deleteEnd = edit.start + edit.count - 1;
    const invalidations: DeletedTableColumnInvalidation[] = [];

    for (const table of Object.values(tables)) {
      if (table.sheetId !== edit.targetSheetId) continue;

      const bounds = getSpreadsheetTableBounds(table);
      const startCol = Math.max(bounds.topLeft.col, deleteStart);
      const endCol = Math.min(bounds.bottomRight.col, deleteEnd);
      if (startCol > endCol) continue;

      const names = new Set<string>();
      for (let col = startCol; col <= endCol; col += 1) {
        const columnName = table.columns[col - bounds.topLeft.col]?.name;
        if (columnName) names.add(columnName);
      }
      if (names.size === 0) continue;

      invalidations.push({
        tableId: table.id,
        tableName: table.name,
        columnNames: [...names],
      });
    }

    return invalidations;
  }

  private tablesOverlap(tables: Record<string, SpreadsheetTable>): boolean {
    const tableList = Object.values(tables);
    for (let leftIndex = 0; leftIndex < tableList.length; leftIndex += 1) {
      for (let rightIndex = leftIndex + 1; rightIndex < tableList.length; rightIndex += 1) {
        if (doSpreadsheetTableRangesOverlap(tableList[leftIndex]!, tableList[rightIndex]!)) {
          return true;
        }
      }
    }
    return false;
  }

  private nextSheetId(): string {
    return `sheet_${++this.sheetCounter}`;
  }

  private nextTableId(): string {
    return `table_${++this.tableCounter}`;
  }

  private nextPivotTableId(): string {
    return `pivot-table-${++this.pivotTableCounter}`;
  }

  private nextDefaultTableName(): string {
    let index = 1;
    while (!this.isTableNameAvailable(`Table${index}`)) {
      index += 1;
    }
    return `Table${index}`;
  }

  private nextDefaultPivotTableName(): string {
    let index = 1;
    while (this.validatePivotTableName(`PivotTable${index}`)) {
      index += 1;
    }
    return `PivotTable${index}`;
  }

  private resolvePivotTable(
    pivotTableIdOrName: string,
  ): SpreadsheetPivotTable | undefined {
    const byId = this.state.pivotTables[pivotTableIdOrName];
    if (byId) return byId;
    const nameKey = pivotTableIdOrName.trim().toUpperCase();
    return Object.values(this.state.pivotTables).find(
      (pivotTable) => pivotTable.name.toUpperCase() === nameKey,
    );
  }

  private validatePivotTableName(
    name: string,
    excludePivotTableId?: PivotTableId,
  ): PivotRefreshError | null {
    if (name.trim().length === 0) {
      return {
        code: "invalidName",
        message: "PivotTable names cannot be empty.",
      };
    }
    const nameKey = name.trim().toUpperCase();
    const conflict = Object.values(this.state.pivotTables).find(
      (pivotTable) =>
        pivotTable.id !== excludePivotTableId
        && pivotTable.name.toUpperCase() === nameKey,
    );
    return conflict
      ? {
          code: "nameConflict",
          message: `PivotTable name "${name.trim()}" is already in use.`,
          pivotTableId: conflict.id,
        }
      : null;
  }

  private commitPivotTableResult(
    pivotTable: SpreadsheetPivotTable,
    definition: PivotDefinition,
    artifacts: ComputedPivotArtifacts,
    advanceSourceRevision: boolean,
  ): PivotTableRefreshResult {
    const source = this.state.pivotSources[pivotTable.sourceId];
    const nextSourceRevision = source
      ? source.revision + (advanceSourceRevision ? 1 : 0)
      : 1;
    const nextPivotTable: SpreadsheetPivotTable = {
      ...pivotTable,
      definition: clonePivotDefinition(definition),
      resultRevision: pivotTable.resultRevision + 1,
    };
    const resultState: PivotTableResultState = {
      pivotTableId: pivotTable.id,
      sourceRevision: nextSourceRevision,
      resultRevision: nextPivotTable.resultRevision,
      result: artifacts.result,
      layout: artifacts.layout,
      region: artifacts.region,
    };

    this.updateDocument((document) => {
      if (source && advanceSourceRevision) {
        document.pivotSources[source.id] = {
          ...clonePivotSource(source),
          revision: nextSourceRevision,
        };
      }
      document.pivotTables[pivotTable.id] = cloneSpreadsheetPivotTable(nextPivotTable);
      this.pivotResultStates.set(pivotTable.id, resultState);
    }, { reapplyFilters: false });

    return {
      ok: true,
      pivotTable: cloneSpreadsheetPivotTable(nextPivotTable),
      resultState: clonePivotTableResultState(resultState),
    };
  }

  private failPivotTableRefresh(
    pivotTable: SpreadsheetPivotTable,
    error: PivotRefreshError,
  ): PivotTableRefreshResult {
    this.recordPivotRefreshErrors([pivotTable.id], error);
    const previousResultState = this.pivotResultStates.get(pivotTable.id);
    return {
      ok: false,
      error: {
        ...error,
        ...(error.blockingRegion
          ? { blockingRegion: clonePivotBlockingRegion(error.blockingRegion) }
          : {}),
      },
      pivotTable: cloneSpreadsheetPivotTable(pivotTable),
      ...(previousResultState
        ? { previousResultState: clonePivotTableResultState(previousResultState) }
        : {}),
    };
  }

  private recordPivotRefreshErrors(
    pivotTableIds: readonly PivotTableId[],
    error: PivotRefreshError,
  ): void {
    let changed = false;
    for (const pivotTableId of pivotTableIds) {
      const pivotTable = this.state.pivotTables[pivotTableId];
      if (!pivotTable) continue;
      const previous = this.pivotResultStates.get(pivotTableId);
      this.pivotResultStates.set(pivotTableId, {
        pivotTableId,
        sourceRevision: previous?.sourceRevision
          ?? this.state.pivotSources[pivotTable.sourceId]?.revision
          ?? 1,
        resultRevision: previous?.resultRevision ?? pivotTable.resultRevision,
        result: previous?.result ?? null,
        layout: previous?.layout ?? null,
        region: previous?.region ?? null,
        lastRefreshError: {
          ...error,
          ...(error.blockingRegion
            ? { blockingRegion: clonePivotBlockingRegion(error.blockingRegion) }
            : {}),
          pivotTableId,
          sourceId: error.sourceId ?? pivotTable.sourceId,
        },
      });
      changed = true;
    }
    if (changed) this.notify();
  }

  private createPivotRefreshError(
    error: unknown,
    context: {
      pivotTableId?: PivotTableId;
      sourceId?: PivotSourceId;
    },
  ): PivotRefreshError {
    if (error instanceof PivotSourceResolutionError) {
      return {
        code: "sourceResolution",
        message: error.message,
        ...(context.pivotTableId ? { pivotTableId: context.pivotTableId } : {}),
        ...(context.sourceId || error.sourceId
          ? { sourceId: context.sourceId ?? error.sourceId }
          : {}),
        detailCode: error.code,
      };
    }
    if (error instanceof PivotComputationError) {
      return {
        code: "computation",
        message: error.message,
        ...(context.pivotTableId ? { pivotTableId: context.pivotTableId } : {}),
        ...(context.sourceId ? { sourceId: context.sourceId } : {}),
        detailCode: error.code,
      };
    }
    throw error;
  }

  private computePivotArtifacts(
    resolvedSource: ResolvedPivotSource,
    definition: PivotDefinition,
    destination: PivotTableDestination,
  ): ComputedPivotArtifacts {
    const result = computePivotResult({
      fields: resolvedSource.fields,
      records: resolvedSource.records,
      definition,
      numericBackend: this.numericBackend,
    });
    const layout = computePivotTabularLayout({
      fields: resolvedSource.fields,
      definition,
      result,
    });
    return {
      result,
      layout,
      region: createPivotGeneratedRegion(
        destination.sheetId,
        destination.anchor,
        layout,
      ),
    };
  }

  private preflightPivotDependencyCycle(
    resolvedSource: ResolvedPivotSource,
    regions: readonly (PivotGeneratedRegion | null)[],
    context: {
      pivotTableId?: PivotTableId;
      sourceId: PivotSourceId;
    },
    options: PivotDependencyPreflightOptions = {},
  ): PivotRefreshError | null {
    const generatedCellKeys = new Set<string>();
    const activeRegions = Array.from(this.pivotResultStates.entries())
      .filter(([pivotTableId]) => (
        !options.excludeActivePivotTableIds?.has(pivotTableId)
      ))
      .map(([, state]) => state.region);
    for (const region of [...activeRegions, ...regions]) {
      if (!region) continue;
      const bounds = normalizeBounds(region.range);
      for (let row = bounds.topLeft.row; row <= bounds.bottomRight.row; row += 1) {
        for (let col = bounds.topLeft.col; col <= bounds.bottomRight.col; col += 1) {
          generatedCellKeys.add(sheetCellKey(region.sheetId, row, col));
        }
      }
    }
    if (generatedCellKeys.size === 0) return null;

    const sourceRows = new Set(resolvedSource.sourceRows);
    if (
      resolvedSource.source.kind === "range"
      && resolvedSource.headerRow !== null
    ) {
      sourceRows.add(resolvedSource.headerRow);
    }
    for (const row of sourceRows) {
      for (const field of resolvedSource.fields) {
        const sourceCellKey = sheetCellKey(
          resolvedSource.sheetId,
          row,
          field.sourceColumn,
        );
        if (this.formulaDependsOnAnyCell(sourceCellKey, generatedCellKeys)) {
          return {
            code: "dependencyCycle",
            message: "PivotTable sources cannot contain formulas that depend on PivotTable output.",
            ...context,
          };
        }
      }
    }
    return null;
  }

  private formulaDependsOnAnyCell(
    formulaCellKey: string,
    targetCellKeys: ReadonlySet<string>,
  ): boolean {
    if (!this.formulaRecalcPlan.graph.has(formulaCellKey)) return false;
    const pending = [formulaCellKey];
    const visited = new Set<string>();
    while (pending.length > 0) {
      const current = pending.pop()!;
      if (visited.has(current)) continue;
      visited.add(current);
      for (const dependency of this.formulaRecalcPlan.graph.get(current) ?? []) {
        if (targetCellKeys.has(dependency)) return true;
        if (this.formulaRecalcPlan.graph.has(dependency)) {
          pending.push(dependency);
        }
      }
    }
    return false;
  }

  private preflightPivotPlacement(
    pivotTableId: PivotTableId | undefined,
    sourceId: PivotSourceId,
    region: PivotGeneratedRegion,
    options: PivotPlacementPreflightOptions = {},
  ): PivotRefreshError | null {
    const context = {
      ...(pivotTableId ? { pivotTableId } : {}),
      sourceId,
    };
    const sheet = this.state.sheets[region.sheetId];
    if (!sheet) {
      return {
        code: "missingDestinationSheet",
        message: `PivotTable destination sheet "${region.sheetId}" does not exist.`,
        ...context,
      };
    }
    if (
      !Number.isInteger(region.anchor.row)
      || !Number.isInteger(region.anchor.col)
      || region.anchor.row < 0
      || region.anchor.col < 0
    ) {
      return {
        code: "invalidDestination",
        message: "PivotTable destinations require a non-negative integer anchor.",
        ...context,
      };
    }

    const bounds = normalizeBounds(region.range);
    if (
      bounds.bottomRight.row >= this.state.config.rows
      || bounds.bottomRight.col >= this.state.config.cols
    ) {
      return {
        code: "destinationOutOfBounds",
        message: "The PivotTable result does not fit within the workbook grid.",
        ...context,
        blockingRegion: this.createPivotBlockingRegion(
          "cell",
          region.sheetId,
          bounds,
        ),
      };
    }

    const source = options.sourceOverride ?? this.state.pivotSources[sourceId];
    const sourceRegion = source ? this.getPivotSourceRegion(source) : null;
    if (
      sourceRegion
      && sourceRegion.sheetId === region.sheetId
      && doBoundsIntersect(bounds, sourceRegion.bounds)
    ) {
      return this.createPivotCollisionError(
        "The PivotTable result overlaps its source.",
        context,
        this.createPivotBlockingRegion(
          "source",
          sourceRegion.sheetId,
          sourceRegion.bounds,
          sourceRegion.objectId,
        ),
      );
    }

    const merge = findIntersectingMerges(sheet, bounds)[0];
    if (merge) {
      return this.createPivotCollisionError(
        "The PivotTable result overlaps merged cells.",
        context,
        this.createPivotBlockingRegion(
          "merge",
          region.sheetId,
          normalizeBounds(merge.region),
          merge.key,
        ),
      );
    }

    for (const table of Object.values(this.state.tables)) {
      if (table.sheetId !== region.sheetId) continue;
      const tableBounds = getSpreadsheetTableBounds(table);
      if (!doBoundsIntersect(bounds, tableBounds)) continue;
      return this.createPivotCollisionError(
        `The PivotTable result overlaps table "${table.name}".`,
        context,
        this.createPivotBlockingRegion(
          "table",
          region.sheetId,
          tableBounds,
          table.id,
        ),
      );
    }

    const excludedPivotTableIds = options.excludePivotTableIds ?? new Set();
    for (const [candidateId, candidateState] of this.pivotResultStates) {
      if (
        candidateId === pivotTableId
        || excludedPivotTableIds.has(candidateId)
        || !candidateState.region
        || candidateState.region.sheetId !== region.sheetId
      ) {
        continue;
      }
      const candidateBounds = normalizeBounds(candidateState.region.range);
      if (!doBoundsIntersect(bounds, candidateBounds)) continue;
      return this.createPivotCollisionError(
        "The PivotTable result overlaps another PivotTable.",
        context,
        this.createPivotBlockingRegion(
          "pivotTable",
          region.sheetId,
          candidateBounds,
          candidateId,
        ),
      );
    }
    for (const candidate of options.proposedRegions ?? []) {
      if (
        candidate.pivotTableId === pivotTableId
        || candidate.region.sheetId !== region.sheetId
      ) {
        continue;
      }
      const candidateBounds = normalizeBounds(candidate.region.range);
      if (!doBoundsIntersect(bounds, candidateBounds)) continue;
      return this.createPivotCollisionError(
        "The PivotTable result overlaps another PivotTable.",
        context,
        this.createPivotBlockingRegion(
          "pivotTable",
          region.sheetId,
          candidateBounds,
          candidate.pivotTableId,
        ),
      );
    }

    for (let row = bounds.topLeft.row; row <= bounds.bottomRight.row; row += 1) {
      for (let col = bounds.topLeft.col; col <= bounds.bottomRight.col; col += 1) {
        const cell = sheet.cells[cellKey(row, col)];
        if (!cell) continue;
        if (cell.spill) {
          return this.createPivotCollisionError(
            "The PivotTable result overlaps a dynamic-array spill.",
            context,
            this.createPivotBlockingRegion(
              "spill",
              region.sheetId,
              this.getSpillBounds(sheet, { row, col }, cell),
            ),
          );
        }
        if (cell.input.trim() !== "" || cell.value !== null) {
          return this.createPivotCollisionError(
            "The PivotTable result overlaps an existing cell value.",
            context,
            this.createPivotBlockingRegion(
              "cell",
              region.sheetId,
              {
                topLeft: { row, col },
                bottomRight: { row, col },
              },
            ),
          );
        }
      }
    }

    return null;
  }

  private getPivotSourceRegion(
    source: PivotSource,
  ): { sheetId: string; bounds: RectBounds; objectId?: string } | null {
    if (source.kind === "range") {
      return {
        sheetId: source.sheetId,
        bounds: normalizeBounds(source.range),
        objectId: source.id,
      };
    }
    const table = this.state.tables[source.tableId];
    return table
      ? {
          sheetId: table.sheetId,
          bounds: getSpreadsheetTableBounds(table),
          objectId: table.id,
        }
      : null;
  }

  private getSpillBounds(
    sheet: Worksheet,
    coord: CellCoord,
    cell: CellData,
  ): RectBounds {
    const anchor = cell.spill?.kind === "child"
      ? cell.spill.anchor
      : coord;
    const anchorCell = sheet.cells[cellKey(anchor.row, anchor.col)];
    if (anchorCell?.spill?.kind !== "anchor") {
      return {
        topLeft: { ...coord },
        bottomRight: { ...coord },
      };
    }
    return {
      topLeft: { ...anchor },
      bottomRight: {
        row: anchor.row + anchorCell.spill.height - 1,
        col: anchor.col + anchorCell.spill.width - 1,
      },
    };
  }

  private createPivotBlockingRegion(
    kind: PivotBlockingRegion["kind"],
    sheetId: string,
    bounds: RectBounds,
    objectId?: string,
  ): PivotBlockingRegion {
    return {
      kind,
      sheetId,
      range: {
        start: { ...bounds.topLeft },
        end: { ...bounds.bottomRight },
      },
      ...(objectId ? { objectId } : {}),
    };
  }

  private createPivotCollisionError(
    message: string,
    context: {
      pivotTableId?: PivotTableId;
      sourceId: PivotSourceId;
    },
    blockingRegion: PivotBlockingRegion,
  ): PivotRefreshError {
    return {
      code: "collision",
      message,
      ...context,
      blockingRegion,
    };
  }

  private isPivotPlacementError(error: PivotRefreshError): boolean {
    return (
      error.code === "missingDestinationSheet"
      || error.code === "invalidDestination"
      || error.code === "destinationOutOfBounds"
      || error.code === "collision"
    );
  }

  private rebuildPivotResultStates(): void {
    this.pivotResultStates.clear();
    const sheetOrder = new Map(
      this.state.sheetOrder.map((sheetId, index) => [sheetId, index]),
    );
    const pivotTables = Object.values(this.state.pivotTables).sort((left, right) => (
      (sheetOrder.get(left.sheetId) ?? Number.MAX_SAFE_INTEGER)
        - (sheetOrder.get(right.sheetId) ?? Number.MAX_SAFE_INTEGER)
      || left.anchor.row - right.anchor.row
      || left.anchor.col - right.anchor.col
      || left.id.localeCompare(right.id)
    ));
    const candidates = new Map<PivotTableId, {
      pivotTable: SpreadsheetPivotTable;
      source: PivotSource;
      resolvedSource: ResolvedPivotSource;
      artifacts: ComputedPivotArtifacts;
    }>();

    for (const pivotTable of pivotTables) {
      const source = this.state.pivotSources[pivotTable.sourceId];
      if (!source) {
        this.pivotResultStates.set(pivotTable.id, {
          pivotTableId: pivotTable.id,
          sourceRevision: 1,
          resultRevision: pivotTable.resultRevision,
          result: null,
          layout: null,
          region: null,
          lastRefreshError: {
            code: "missingSource",
            message: `Pivot source "${pivotTable.sourceId}" does not exist.`,
            pivotTableId: pivotTable.id,
            sourceId: pivotTable.sourceId,
          },
        });
        continue;
      }

      try {
        const resolvedSource = this.resolvePivotSource(source);
        const artifacts = this.computePivotArtifacts(
          resolvedSource,
          pivotTable.definition,
          {
            sheetId: pivotTable.sheetId,
            anchor: pivotTable.anchor,
          },
        );
        candidates.set(pivotTable.id, {
          pivotTable,
          source,
          resolvedSource,
          artifacts,
        });
      } catch (error) {
        this.pivotResultStates.set(pivotTable.id, {
          pivotTableId: pivotTable.id,
          sourceRevision: source.revision,
          resultRevision: pivotTable.resultRevision,
          result: null,
          layout: null,
          region: null,
          lastRefreshError: this.createPivotRefreshError(error, {
            pivotTableId: pivotTable.id,
            sourceId: pivotTable.sourceId,
          }),
        });
      }
    }

    const candidateRegions = Array.from(candidates.values())
      .map((candidate) => candidate.artifacts.region);
    for (const pivotTable of pivotTables) {
      const candidate = candidates.get(pivotTable.id);
      if (!candidate) continue;
      const dependencyError = this.preflightPivotDependencyCycle(
        candidate.resolvedSource,
        candidateRegions,
        {
          pivotTableId: pivotTable.id,
          sourceId: pivotTable.sourceId,
        },
      );
      const placementError = dependencyError
        ?? this.preflightPivotPlacement(
          pivotTable.id,
          pivotTable.sourceId,
          candidate.artifacts.region,
        );
      this.pivotResultStates.set(pivotTable.id, {
        pivotTableId: pivotTable.id,
        sourceRevision: candidate.source.revision,
        resultRevision: pivotTable.resultRevision,
        result: candidate.artifacts.result,
        layout: candidate.artifacts.layout,
        region: placementError ? null : candidate.artifacts.region,
        ...(placementError ? { lastRefreshError: placementError } : {}),
      });
    }
  }

  private normalizeTableBounds(start: CellCoord, end: CellCoord): RectBounds | null {
    if (
      !Number.isInteger(start.row)
      || !Number.isInteger(start.col)
      || !Number.isInteger(end.row)
      || !Number.isInteger(end.col)
    ) {
      return null;
    }

    const bounds = normalizeSpreadsheetTableBounds(start, end);
    if (
      bounds.topLeft.row < 0
      || bounds.topLeft.col < 0
      || bounds.bottomRight.row >= this.state.config.rows
      || bounds.bottomRight.col >= this.state.config.cols
    ) {
      return null;
    }

    return bounds;
  }

  private getTableBodyRowMetrics(table: SpreadsheetTable): TableBodyRowMetrics {
    const bounds = getSpreadsheetTableBounds(table);
    const dataBodyBounds = getSpreadsheetTableDataBodyBounds(table);
    const bodyStartRow = table.hasHeaders ? bounds.topLeft.row + 1 : bounds.topLeft.row;
    const bodyEndRow = dataBodyBounds?.bottomRight.row ?? bodyStartRow - 1;
    return {
      bounds,
      bodyStartRow,
      bodyRowCount: Math.max(0, bodyEndRow - bodyStartRow + 1),
    };
  }

  private normalizeTableDuplicateColumnIndexes(
    table: SpreadsheetTable,
    columnIndexes: readonly number[],
  ): number[] {
    const columnCount = table.columns.length;
    return [...new Set(columnIndexes)]
      .filter((index) => Number.isInteger(index) && index >= 0 && index < columnCount)
      .sort((left, right) => left - right);
  }

  private getTableRemoveDuplicatesRowPlan(
    sheet: Worksheet,
    table: SpreadsheetTable,
    columnIndexes: readonly number[],
  ): { duplicateRows: number[]; keepRows: number[] } {
    const metrics = this.getTableBodyRowMetrics(table);
    const seen = new Set<string>();
    const duplicateRows: number[] = [];
    const keepRows: number[] = [];

    for (let offset = 0; offset < metrics.bodyRowCount; offset += 1) {
      const row = metrics.bodyStartRow + offset;
      const key = this.getTableRemoveDuplicatesRowKey(sheet, table, row, columnIndexes);
      if (seen.has(key)) {
        duplicateRows.push(row);
      } else {
        seen.add(key);
        keepRows.push(row);
      }
    }

    return { duplicateRows, keepRows };
  }

  private getTableRemoveDuplicatesRowKey(
    sheet: Worksheet,
    table: SpreadsheetTable,
    row: number,
    columnIndexes: readonly number[],
  ): string {
    const bounds = getSpreadsheetTableBounds(table);
    return JSON.stringify(columnIndexes.map((columnIndex) => {
      const col = bounds.topLeft.col + columnIndex;
      return this.getRemoveDuplicatesValueKey(sheet.cells[cellKey(row, col)]?.value ?? null);
    }));
  }

  private getRemoveDuplicatesValueKey(value: CellValue): string {
    if (value === null || value === "") return "blank:";
    if (typeof value === "boolean") return `boolean:${value}`;
    if (typeof value === "string") return `text:${value.toLocaleLowerCase(this.locale)}`;
    if (typeof value === "number") return `number:${value}`;
    if (isNumericValue(value)) return `number:${this.numericBackend.toCanonicalString(value)}`;
    if (isError(value)) return `error:${value.type}`;
    return `text:${String(value).toLocaleLowerCase(this.locale)}`;
  }

  private applyTableRemoveDuplicatesRows(
    document: SpreadsheetDocumentState,
    table: SpreadsheetTable,
    keepRows: readonly number[],
    nextBounds: RectBounds,
  ): void {
    const sheet = document.sheets[table.sheetId];
    if (!sheet) return;

    const currentBounds = getSpreadsheetTableBounds(table);
    const metrics = this.getTableBodyRowMetrics(table);
    const rowSnapshots = new Map<number, Map<number, CellData | undefined>>();
    for (const sourceRow of keepRows) {
      const snapshot = new Map<number, CellData | undefined>();
      for (let col = currentBounds.topLeft.col; col <= currentBounds.bottomRight.col; col += 1) {
        const cell = sheet.cells[cellKey(sourceRow, col)];
        snapshot.set(col, cell ? this.cloneSortedCell(cell) : undefined);
      }
      rowSnapshots.set(sourceRow, snapshot);
    }

    table.columns = table.columns.map((column, columnIndex) => {
      const nextColumn = { ...column };
      delete nextColumn.calculatedFormulaOverrides;
      const overrides = this.projectRemoveDuplicatesCalculatedFormulaOverrides(
        column.calculatedFormulaOverrides,
        keepRows,
        metrics.bodyStartRow,
      );
      if (overrides) {
        nextColumn.calculatedFormulaOverrides = overrides;
      }
      nextColumn.index = columnIndex;
      return nextColumn;
    });

    for (let offset = 0; offset < keepRows.length; offset += 1) {
      const sourceRow = keepRows[offset]!;
      const destinationRow = metrics.bodyStartRow + offset;
      const snapshot = rowSnapshots.get(sourceRow);
      if (!snapshot) continue;

      for (let col = currentBounds.topLeft.col; col <= currentBounds.bottomRight.col; col += 1) {
        const key = cellKey(destinationRow, col);
        const sourceCell = snapshot.get(col);
        if (!sourceCell) {
          delete sheet.cells[key];
          continue;
        }

        sheet.cells[key] = this.prepareSortedCell(sourceCell, sourceRow, destinationRow);
      }
    }

    for (let row = metrics.bodyStartRow + keepRows.length; row <= currentBounds.bottomRight.row; row += 1) {
      for (let col = currentBounds.topLeft.col; col <= currentBounds.bottomRight.col; col += 1) {
        delete sheet.cells[cellKey(row, col)];
      }
    }

    table.range = boundsToCellRange(nextBounds, table.range.sheet);
    this.applyTableCalculatedColumnCells(document, table);
    if (table.showTotals) {
      this.applyTableTotalRowCells(document, table);
    }
  }

  private projectRemoveDuplicatesCalculatedFormulaOverrides(
    overrides: SpreadsheetTableColumn["calculatedFormulaOverrides"],
    keepRows: readonly number[],
    bodyStartRow: number,
  ): SpreadsheetTableColumn["calculatedFormulaOverrides"] {
    if (!overrides) return undefined;

    const nextOverrides: Record<number, true> = {};
    for (let offset = 0; offset < keepRows.length; offset += 1) {
      const sourceRow = keepRows[offset]!;
      if (overrides[sourceRow]) {
        nextOverrides[bodyStartRow + offset] = true;
      }
    }

    return Object.keys(nextOverrides).length > 0 ? nextOverrides : undefined;
  }

  private getTableColumnNames(
    sheet: Worksheet,
    bounds: RectBounds,
    hasHeaders: boolean,
  ): string[] {
    const width = bounds.bottomRight.col - bounds.topLeft.col + 1;
    const requestedNames = hasHeaders
      ? Array.from({ length: width }, (_, index) => {
          const col = bounds.topLeft.col + index;
          return sheet.cells[cellKey(bounds.topLeft.row, col)]?.input;
        })
      : [];
    return createSpreadsheetTableColumnNames(width, requestedNames);
  }

  private findHeaderTableForCoord(
    tables: Record<string, SpreadsheetTable>,
    sheetId: string,
    coord: CellCoord,
  ): SpreadsheetTable | undefined {
    return Object.values(tables).find((table) => {
      if (!table.hasHeaders || table.sheetId !== sheetId) return false;
      const bounds = getSpreadsheetTableBounds(table);
      return (
        coord.row === bounds.topLeft.row
        && coord.col >= bounds.topLeft.col
        && coord.col <= bounds.bottomRight.col
      );
    });
  }

  private getSyncedTableHeaderColumns(
    sheet: Worksheet,
    table: SpreadsheetTable,
  ): { columns: SpreadsheetTableColumn[]; renames: TableColumnRename[] } {
    const bounds = getSpreadsheetTableBounds(table);
    const nextNames = this.getTableColumnNames(sheet, bounds, true);
    const renames: TableColumnRename[] = [];
    const columns = nextNames.map((name, index) => {
      const current = table.columns[index];
      if (current?.name !== undefined && current.name !== name) {
        renames.push({
          oldName: current.name,
          newName: name,
        });
      }

      return {
        id: current?.id ?? `column_${index + 1}`,
        name,
        index,
        ...(current?.calculatedFormula ? { calculatedFormula: current.calculatedFormula } : {}),
        ...withCalculatedFormulaOverrides(current?.calculatedFormulaOverrides),
        ...(current?.total ? { total: cloneTableColumnTotal(current.total) } : {}),
      };
    });

    return { columns, renames };
  }

  private rewriteTableColumnReferences(
    document: SpreadsheetDocumentState,
    table: SpreadsheetTable,
    renames: readonly TableColumnRename[],
  ): void {
    if (renames.length === 0) return;

    const tableBounds = getSpreadsheetTableBounds(table);
    for (const column of table.columns) {
      if (!column.calculatedFormula) continue;

      let nextFormula = column.calculatedFormula;
      for (const rename of renames) {
        nextFormula = renameTableColumnRefsInFormula(nextFormula, {
          tableName: table.name,
          oldColumnName: rename.oldName,
          newColumnName: rename.newName,
          includeImplicit: true,
        });
      }
      column.calculatedFormula = nextFormula;
    }

    for (const worksheet of Object.values(document.sheets)) {
      for (const [key, cell] of Object.entries(worksheet.cells)) {
        if (!isFormulaInput(cell.input)) continue;

        const coord = parseCellCoordKey(key);
        const includeImplicit = (
          worksheet.id === table.sheetId
          && coord !== null
          && boundsContainCoord(tableBounds, coord)
        );
        let nextInput = cell.input;
        for (const rename of renames) {
          nextInput = renameTableColumnRefsInFormula(nextInput, {
            tableName: table.name,
            oldColumnName: rename.oldName,
            newColumnName: rename.newName,
            includeImplicit,
          });
        }

        if (nextInput === cell.input) continue;

        cell.input = nextInput;
        parseInput(
          cell,
          this.numericBackend,
          this.locale,
          this.dateOrderPreference,
          this.decimalSeparator,
          this.thousandsSeparator,
          this.functionLanguage,
          "canonical",
          this.formulaFunctionRegistry,
        );
      }
    }
  }

  private rewriteDeletedTableColumnReferences(
    document: SpreadsheetDocumentState,
    invalidations: readonly DeletedTableColumnInvalidation[],
  ): void {
    if (invalidations.length === 0) return;

    for (const table of Object.values(document.tables)) {
      for (const column of table.columns) {
        if (column.calculatedFormula) {
          let nextFormula = column.calculatedFormula;
          for (const invalidation of invalidations) {
            nextFormula = invalidateTableColumnRefsInFormula(nextFormula, {
              tableName: invalidation.tableName,
              columnNames: invalidation.columnNames,
              includeImplicit: table.id === invalidation.tableId,
            });
          }
          column.calculatedFormula = nextFormula;
        }

        if (column.total?.customFormula) {
          let nextFormula = column.total.customFormula;
          for (const invalidation of invalidations) {
            nextFormula = invalidateTableColumnRefsInFormula(nextFormula, {
              tableName: invalidation.tableName,
              columnNames: invalidation.columnNames,
              includeImplicit: table.id === invalidation.tableId,
            });
          }
          column.total = {
            ...column.total,
            customFormula: nextFormula,
          };
        }
      }
    }

    for (const worksheet of Object.values(document.sheets)) {
      for (const [key, cell] of Object.entries(worksheet.cells)) {
        if (!isFormulaInput(cell.input)) continue;

        const coord = parseCellCoordKey(key);
        let nextInput = cell.input;
        for (const invalidation of invalidations) {
          const table = document.tables[invalidation.tableId];
          const includeImplicit = (
            !!table
            && worksheet.id === table.sheetId
            && coord !== null
            && boundsContainCoord(getSpreadsheetTableBounds(table), coord)
          );
          nextInput = invalidateTableColumnRefsInFormula(nextInput, {
            tableName: invalidation.tableName,
            columnNames: invalidation.columnNames,
            includeImplicit,
          });
        }

        if (nextInput === cell.input) continue;

        cell.input = nextInput;
        parseInput(
          cell,
          this.numericBackend,
          this.locale,
          this.dateOrderPreference,
          this.decimalSeparator,
          this.thousandsSeparator,
          this.functionLanguage,
          "canonical",
          this.formulaFunctionRegistry,
        );
      }
    }
  }

  private syncTableAutoExpansionForCellEdits(
    document: SpreadsheetDocumentState,
    edits: readonly TableAutoExpansionCellEdit[],
  ): Set<string> {
    const expandedTableIds = new Set<string>();
    if (edits.length === 0) return expandedTableIds;

    const originalBounds = new Map(
      Object.values(document.tables).map((table) => [
        table.id,
        getSpreadsheetTableBounds(table),
      ]),
    );
    const sortedEdits = [...edits]
      .sort((a, b) =>
        a.sheetId.localeCompare(b.sheetId)
        || a.coord.row - b.coord.row
        || a.coord.col - b.coord.col
      );
    const seen = new Set<string>();
    const plans = new Map<string, TableAutoExpansionPlan>();
    for (const edit of sortedEdits) {
      const key = `${edit.sheetId}!${cellKey(edit.coord.row, edit.coord.col)}`;
      if (seen.has(key)) continue;
      seen.add(key);

      const sheet = document.sheets[edit.sheetId];
      const cell = sheet?.cells[cellKey(edit.coord.row, edit.coord.col)];
      if (!sheet || !cell || cell.input.trim() === "") continue;

      const candidate = this.findTableAutoExpansionCandidate(
        document.tables,
        originalBounds,
        edit.sheetId,
        edit.coord,
      );
      if (!candidate) continue;

      const plan = plans.get(candidate.table.id) ?? {
        table: candidate.table,
        originalBounds: originalBounds.get(candidate.table.id)
          ?? getSpreadsheetTableBounds(candidate.table),
        rowIndexes: new Set<number>(),
        columnIndexes: new Set<number>(),
      };
      if (candidate.direction === "row") {
        plan.rowIndexes.add(candidate.index);
      } else {
        plan.columnIndexes.add(candidate.index);
      }
      plans.set(candidate.table.id, plan);
    }

    for (const plan of plans.values()) {
      const bounds = this.getTableAutoExpansionBounds(plan);
      if (!bounds) continue;

      if (this.applyTableAutoExpansionBounds(document, plan.table, bounds)) {
        expandedTableIds.add(plan.table.id);
      }
    }

    return expandedTableIds;
  }

  private findTableAutoExpansionCandidate(
    tables: Record<string, SpreadsheetTable>,
    originalBounds: ReadonlyMap<string, RectBounds>,
    sheetId: string,
    coord: CellCoord,
  ): TableAutoExpansionCandidate | null {
    for (const table of Object.values(tables)) {
      if (table.sheetId !== sheetId) continue;

      const initialBounds = originalBounds.get(table.id)
        ?? getSpreadsheetTableBounds(table);
      const totalRow = getSpreadsheetTableTotalRowIndex(table);
      const initialLastEditableTableRow = totalRow === null
        ? initialBounds.bottomRight.row
        : initialBounds.bottomRight.row - 1;

      if (
        totalRow === null
        && coord.row > initialBounds.bottomRight.row
        && coord.col >= initialBounds.topLeft.col
        && coord.col <= initialBounds.bottomRight.col
      ) {
        return {
          table,
          direction: "row",
          index: coord.row,
        };
      }

      if (
        coord.col > initialBounds.bottomRight.col
        && coord.row >= initialBounds.topLeft.row
        && coord.row <= initialLastEditableTableRow
      ) {
        return {
          table,
          direction: "column",
          index: coord.col,
        };
      }
    }

    return null;
  }

  private getTableAutoExpansionBounds(plan: TableAutoExpansionPlan): RectBounds | null {
    let bottomRow = plan.originalBounds.bottomRight.row;
    for (
      let row = plan.originalBounds.bottomRight.row + 1;
      plan.rowIndexes.has(row);
      row += 1
    ) {
      bottomRow = row;
    }

    let rightCol = plan.originalBounds.bottomRight.col;
    for (
      let col = plan.originalBounds.bottomRight.col + 1;
      plan.columnIndexes.has(col);
      col += 1
    ) {
      rightCol = col;
    }

    if (
      bottomRow === plan.originalBounds.bottomRight.row
      && rightCol === plan.originalBounds.bottomRight.col
    ) {
      return null;
    }

    return {
      topLeft: { ...plan.originalBounds.topLeft },
      bottomRight: {
        row: bottomRow,
        col: rightCol,
      },
    };
  }

  private applyTableAutoExpansionBounds(
    document: SpreadsheetDocumentState,
    table: SpreadsheetTable,
    bounds: RectBounds,
  ): boolean {
    const sheet = document.sheets[table.sheetId];
    if (!sheet) return false;

    const normalizedBounds = this.normalizeTableBounds(bounds.topLeft, bounds.bottomRight);
    if (!normalizedBounds) return false;
    if (this.hasPivotGeneratedRegionIntersection(table.sheetId, normalizedBounds)) {
      return false;
    }

    const range = boundsToCellRange(normalizedBounds, table.range.sheet);
    const probe = {
      sheetId: table.sheetId,
      range,
    };
    if (
      Object.values(document.tables).some((candidate) =>
        candidate.id !== table.id
        && doSpreadsheetTableRangesOverlap(candidate, probe)
      )
    ) {
      return false;
    }

    const target = document.tables[table.id];
    if (!target) return false;

    const columns = this.getResizedTableColumns(sheet, table, normalizedBounds);
    const resizedProbe: SpreadsheetTable = {
      ...target,
      range,
      columns,
    };
    const filter = this.getResizedTableFilter(
      target.filter,
      getSpreadsheetTableFilterBounds(resizedProbe),
    );

    target.range = range;
    target.columns = columns.map((column) => ({
      ...column,
      ...(column.calculatedFormula ? { calculatedFormula: column.calculatedFormula } : {}),
      ...withCalculatedFormulaOverrides(column.calculatedFormulaOverrides),
      ...(column.total ? { total: cloneTableColumnTotal(column.total) } : {}),
    }));
    if (filter) {
      target.filter = {
        criteria: Object.fromEntries(
          Object.entries(filter.criteria).map(([col, criterion]) => [
            col,
            cloneFilterCriterion(criterion),
          ]),
        ) as Record<number, WorksheetFilterCriterion>,
        ...(filter.sort ? { sort: this.cloneFilterSort(filter.sort) } : {}),
      };
    } else {
      delete target.filter;
    }

    this.ensureTableHeaderCells(document, target);
    return true;
  }

  private applyTableAutoExpansionFollowers(
    document: SpreadsheetDocumentState,
    tableIds: ReadonlySet<string>,
  ): void {
    for (const tableId of tableIds) {
      const table = document.tables[tableId];
      if (!table) continue;

      this.applyTableCalculatedColumnCells(document, table);
      if (table.showTotals) {
        this.applyTableTotalRowCells(document, table);
      }
    }
  }

  private syncTableHeaderForCellEdit(
    document: SpreadsheetDocumentState,
    sheetId: string,
    coord: CellCoord,
  ): boolean {
    const table = this.findHeaderTableForCoord(document.tables, sheetId, coord);
    const sheet = document.sheets[sheetId];
    if (!table || !sheet) return false;

    const { columns, renames } = this.getSyncedTableHeaderColumns(sheet, table);
    if (renames.length === 0) return false;

    table.columns = columns;
    this.rewriteTableColumnReferences(document, table, renames);
    if (table.showTotals) {
      this.applyTableTotalRowCells(document, table);
    }
    this.rebuildFormulaPlan(document);
    return true;
  }

  private findDataBodyTableForCoord(
    tables: Record<string, SpreadsheetTable>,
    sheetId: string,
    coord: CellCoord,
  ): { table: SpreadsheetTable; columnIndex: number; bodyBounds: RectBounds } | null {
    for (const table of Object.values(tables)) {
      if (table.sheetId !== sheetId) continue;

      const bodyBounds = getSpreadsheetTableDataBodyBounds(table);
      if (!bodyBounds || !boundsContainCoord(bodyBounds, coord)) continue;

      const tableBounds = getSpreadsheetTableBounds(table);
      const columnIndex = coord.col - tableBounds.topLeft.col;
      if (columnIndex < 0 || columnIndex >= table.columns.length) continue;

      return { table, columnIndex, bodyBounds };
    }

    return null;
  }

  private normalizeTableCalculatedFormulaForTopBodyRow(
    input: string,
    sourceRow: number,
    bodyStartRow: number,
  ): string {
    return translateFormulaReferences(input, bodyStartRow - sourceRow, 0);
  }

  private getTableCalculatedFormulaForRow(
    column: SpreadsheetTableColumn,
    row: number,
    bodyStartRow: number,
  ): string | null {
    return column.calculatedFormula
      ? translateFormulaReferences(column.calculatedFormula, row - bodyStartRow, 0)
      : null;
  }

  private applyTableCalculatedColumnCells(
    document: SpreadsheetDocumentState,
    table: SpreadsheetTable,
    columnIndex?: number,
  ): void {
    const sheet = document.sheets[table.sheetId];
    if (!sheet) return;

    const startIndex = columnIndex ?? 0;
    const endIndex = columnIndex ?? table.columns.length - 1;
    for (let index = startIndex; index <= endIndex; index += 1) {
      const column = table.columns[index];
      if (!column?.calculatedFormula) continue;

      const columnBounds = getSpreadsheetTableColumnDataBodyBounds(table, index);
      if (!columnBounds) continue;

      const bodyStartRow = columnBounds.topLeft.row;
      for (let row = columnBounds.topLeft.row; row <= columnBounds.bottomRight.row; row += 1) {
        if (column.calculatedFormulaOverrides?.[row]) continue;

        const key = cellKey(row, columnBounds.topLeft.col);
        const format = cloneCellFormat(sheet.cells[key]?.format);
        const formula = this.getTableCalculatedFormulaForRow(column, row, bodyStartRow);
        if (!formula) continue;

        sheet.cells[key] = this.parseCellInput(formula, {
          format,
          formulaMode: "canonical",
        });
        this.syncFormulaPlanCell(document, table.sheetId, key);
      }
    }
  }

  private refreshTableCalculatedColumnFormulasFromBody(
    document: SpreadsheetDocumentState,
    table: SpreadsheetTable,
  ): void {
    const sheet = document.sheets[table.sheetId];
    if (!sheet) return;

    for (let index = 0; index < table.columns.length; index += 1) {
      const column = table.columns[index];
      if (!column?.calculatedFormula) continue;

      const columnBounds = getSpreadsheetTableColumnDataBodyBounds(table, index);
      if (!columnBounds) continue;

      let nextFormula: string | null = null;
      for (let row = columnBounds.topLeft.row; row <= columnBounds.bottomRight.row; row += 1) {
        if (column.calculatedFormulaOverrides?.[row]) continue;

        const cell = sheet.cells[cellKey(row, columnBounds.topLeft.col)];
        if (!cell || !isFormulaInput(cell.input)) continue;

        nextFormula = this.normalizeTableCalculatedFormulaForTopBodyRow(
          cell.input,
          row,
          columnBounds.topLeft.row,
        );
        break;
      }

      if (nextFormula) {
        column.calculatedFormula = nextFormula;
      }
    }
  }

  private getTableCalculatedColumnGroupKey(tableId: string, columnIndex: number): string {
    return `${tableId}:${columnIndex}`;
  }

  private isTableCalculatedColumnFullyOverridden(
    table: SpreadsheetTable,
    columnIndex: number,
    overrides: SpreadsheetTableColumn["calculatedFormulaOverrides"],
  ): boolean {
    const columnBounds = getSpreadsheetTableColumnDataBodyBounds(table, columnIndex);
    if (!columnBounds) return true;

    for (let row = columnBounds.topLeft.row; row <= columnBounds.bottomRight.row; row += 1) {
      if (!overrides?.[row]) return false;
    }

    return true;
  }

  private syncTableCalculatedColumnsForCellEdits(
    document: SpreadsheetDocumentState,
    edits: readonly TableCalculatedColumnCellEdit[],
  ): boolean {
    if (edits.length === 0) return false;

    const groups = new Map<string, {
      table: SpreadsheetTable;
      columnIndex: number;
      col: number;
      bodyBounds: RectBounds;
      formulaRows: number[];
      overrideRows: number[];
    }>();
    for (const edit of edits) {
      const target = this.findDataBodyTableForCoord(document.tables, edit.sheetId, edit.coord);
      if (!target) continue;

      const groupKey = this.getTableCalculatedColumnGroupKey(target.table.id, target.columnIndex);
      const group = groups.get(groupKey) ?? {
        table: target.table,
        columnIndex: target.columnIndex,
        col: edit.coord.col,
        bodyBounds: target.bodyBounds,
        formulaRows: [],
        overrideRows: [],
      };
      if (edit.kind === "formula") {
        group.formulaRows.push(edit.coord.row);
      } else {
        group.overrideRows.push(edit.coord.row);
      }
      groups.set(groupKey, group);
    }

    let changed = false;
    for (const group of groups.values()) {
      const sheet = document.sheets[group.table.sheetId];
      const column = group.table.columns[group.columnIndex];
      if (!sheet || !column) continue;

      let calculatedFormula = column.calculatedFormula;
      let overrides = cloneCalculatedFormulaOverrides(column.calculatedFormulaOverrides) ?? {};
      if (group.formulaRows.length > 0) {
        const sourceRow = group.formulaRows[group.formulaRows.length - 1]!;
        const sourceCell = sheet.cells[cellKey(sourceRow, group.col)];
        if (!sourceCell || !isFormulaInput(sourceCell.input)) continue;

        const nextFormula = this.normalizeTableCalculatedFormulaForTopBodyRow(
          sourceCell.input,
          sourceRow,
          group.bodyBounds.topLeft.row,
        );
        if (nextFormula !== calculatedFormula) {
          overrides = {};
        }
        calculatedFormula = nextFormula;

        for (const row of group.formulaRows) {
          delete overrides[row];
        }
        for (const row of group.overrideRows) {
          overrides[row] = true;
        }

        const nextColumn: SpreadsheetTableColumn = {
          ...column,
          calculatedFormula,
          ...(column.total ? { total: cloneTableColumnTotal(column.total) } : {}),
        };
        delete nextColumn.calculatedFormulaOverrides;
        const nextOverrides = cloneCalculatedFormulaOverrides(overrides);
        if (nextOverrides) {
          nextColumn.calculatedFormulaOverrides = nextOverrides;
        }
        group.table.columns[group.columnIndex] = nextColumn;
        this.applyTableCalculatedColumnCells(document, group.table, group.columnIndex);
        changed = true;
        continue;
      }

      if (!calculatedFormula) continue;

      for (const row of group.overrideRows) {
        overrides[row] = true;
      }

      const nextColumn: SpreadsheetTableColumn = {
        ...column,
        ...(column.total ? { total: cloneTableColumnTotal(column.total) } : {}),
      };
      if (this.isTableCalculatedColumnFullyOverridden(
        group.table,
        group.columnIndex,
        overrides,
      )) {
        delete nextColumn.calculatedFormula;
        delete nextColumn.calculatedFormulaOverrides;
      } else {
        nextColumn.calculatedFormula = calculatedFormula;
        const nextOverrides = cloneCalculatedFormulaOverrides(overrides);
        if (nextOverrides) {
          nextColumn.calculatedFormulaOverrides = nextOverrides;
        } else {
          delete nextColumn.calculatedFormulaOverrides;
        }
      }
      group.table.columns[group.columnIndex] = nextColumn;
      changed = true;
    }

    return changed;
  }

  private getResizedTableColumns(
    sheet: Worksheet,
    table: SpreadsheetTable,
    bounds: RectBounds,
  ) {
    const width = bounds.bottomRight.col - bounds.topLeft.col + 1;
    const requestedNames = Array.from({ length: width }, (_, index) => {
      const existingName = table.columns[index]?.name;
      if (existingName) return existingName;
      if (!table.hasHeaders) return undefined;

      const col = bounds.topLeft.col + index;
      return sheet.cells[cellKey(bounds.topLeft.row, col)]?.input;
    });

    return createSpreadsheetTableColumns(createSpreadsheetTableColumnNames(width, requestedNames))
      .map((column, index) => {
        const current = table.columns[index];
        const total = cloneTableColumnTotal(current?.total);
        return {
          ...column,
          ...(current?.calculatedFormula ? { calculatedFormula: current.calculatedFormula } : {}),
          ...withCalculatedFormulaOverrides(current?.calculatedFormulaOverrides),
          ...(total ? { total } : {}),
        };
      });
  }

  private getResizedTableFilter(
    filter: SpreadsheetTableFilter | undefined,
    bounds: RectBounds,
  ): SpreadsheetTableFilter | undefined {
    if (!filter) return undefined;

    const criteria = Object.fromEntries(
      Object.entries(filter.criteria).flatMap(([key, criterion]) => {
        const col = Number(key);
        if (
          !Number.isInteger(col)
          || col < bounds.topLeft.col
          || col > bounds.bottomRight.col
        ) {
          return [];
        }

        const normalized = this.normalizeFilterCriterion(criterion);
        return normalized ? [[col, normalized]] : [];
      }),
    ) as Record<number, WorksheetFilterCriterion>;
    const sort = this.normalizeFilterSort(filter.sort, bounds);

    if (Object.keys(criteria).length === 0 && !sort) {
      return undefined;
    }

    return {
      criteria,
      ...(sort ? { sort } : {}),
    };
  }

  private resolveTableColumnIndex(
    table: SpreadsheetTable,
    columnIdOrIndex: string | number,
  ): number {
    if (typeof columnIdOrIndex === "number") {
      return Number.isInteger(columnIdOrIndex)
        && columnIdOrIndex >= 0
        && columnIdOrIndex < table.columns.length
        ? columnIdOrIndex
        : -1;
    }

    const key = columnIdOrIndex.trim().toUpperCase();
    return table.columns.findIndex((column) =>
      column.id.toUpperCase() === key || column.name.toUpperCase() === key
    );
  }

  private rowSegmentHasContent(
    sheet: Worksheet,
    row: number,
    bounds: RectBounds,
  ): boolean {
    for (let col = bounds.topLeft.col; col <= bounds.bottomRight.col; col += 1) {
      const cell = sheet.cells[cellKey(row, col)];
      if (cell && (cell.input.trim() !== "" || cell.value !== null)) {
        return true;
      }
    }
    return false;
  }

  private tableBoundsOverlapOtherTable(table: SpreadsheetTable, bounds: RectBounds): boolean {
    const probe = {
      sheetId: table.sheetId,
      range: boundsToCellRange(bounds),
    };
    return Object.values(this.state.tables).some((candidate) =>
      candidate.id !== table.id && doSpreadsheetTableRangesOverlap(candidate, probe)
    );
  }

  private getTableTotalFormula(
    table: SpreadsheetTable,
    columnIndex: number,
    totalFunction: SpreadsheetTableTotalFunction,
  ): string | null {
    const functionNum = TABLE_TOTAL_SUBTOTAL_FUNCTIONS[totalFunction];
    if (!functionNum) return null;

    const columnBodyBounds = getSpreadsheetTableColumnDataBodyBounds(table, columnIndex);
    if (!columnBodyBounds) return null;

    const columnName = table.columns[columnIndex]?.name ?? "";
    const reference = formatStructuredReferenceColumn(columnName)
      ?? formatA1Range(columnBodyBounds);
    return `=SUBTOTAL(${functionNum},${reference})`;
  }

  private clearTableTotalRowCells(
    document: SpreadsheetDocumentState,
    table: SpreadsheetTable,
  ): void {
    const sheet = document.sheets[table.sheetId];
    const totalRow = getSpreadsheetTableTotalRowIndex(table);
    if (!sheet || totalRow === null) return;

    const bounds = getSpreadsheetTableBounds(table);
    for (let col = bounds.topLeft.col; col <= bounds.bottomRight.col; col += 1) {
      const key = cellKey(totalRow, col);
      delete sheet.cells[key];
      this.syncFormulaPlanCell(document, table.sheetId, key);
    }
  }

  private ensureTableHeaderCells(
    document: SpreadsheetDocumentState,
    table: SpreadsheetTable,
  ): void {
    if (!table.hasHeaders) return;

    const sheet = document.sheets[table.sheetId];
    if (!sheet) return;

    const bounds = getSpreadsheetTableBounds(table);
    for (let columnIndex = 0; columnIndex < table.columns.length; columnIndex += 1) {
      const col = bounds.topLeft.col + columnIndex;
      if (col > bounds.bottomRight.col) break;

      const column = table.columns[columnIndex];
      if (!column) continue;

      const key = cellKey(bounds.topLeft.row, col);
      if (sheet.cells[key]?.input === column.name) continue;

      const format = cloneCellFormat(sheet.cells[key]?.format);
      sheet.cells[key] = this.parseCellInput(column.name, { format });
      this.syncFormulaPlanCell(document, table.sheetId, key);
    }
  }

  private applyTableTotalRowCells(
    document: SpreadsheetDocumentState,
    table: SpreadsheetTable,
  ): void {
    const sheet = document.sheets[table.sheetId];
    const totalRow = getSpreadsheetTableTotalRowIndex(table);
    if (!sheet || totalRow === null) return;

    const bounds = getSpreadsheetTableBounds(table);
    for (let columnIndex = 0; columnIndex < table.columns.length; columnIndex += 1) {
      const col = bounds.topLeft.col + columnIndex;
      if (col > bounds.bottomRight.col) break;

      const key = cellKey(totalRow, col);
      const total = table.columns[columnIndex]?.total;
      const formula = total ? this.getTableTotalFormula(table, columnIndex, total.function) : null;
      if (formula) {
        sheet.cells[key] = this.parseCellInput(formula, { formulaMode: "canonical" });
      } else if (columnIndex === 0) {
        sheet.cells[key] = this.parseCellInput(TABLE_TOTAL_LABEL);
      } else {
        delete sheet.cells[key];
      }
      this.syncFormulaPlanCell(document, table.sheetId, key);
    }
  }

  private isTableNameAvailable(name: string, excludeTableId?: string): boolean {
    if (!isValidSpreadsheetTableName(name)) return false;

    const key = normalizeSpreadsheetTableNameKey(name);
    if (this.state.namedRanges[key]) return false;

    return !Object.values(this.state.tables).some((table) =>
      table.id !== excludeTableId
      && normalizeSpreadsheetTableNameKey(table.name) === key
    );
  }

  private resolveTable(tableIdOrName: string): SpreadsheetTable | undefined {
    return this.state.tables[tableIdOrName]
      ?? findSpreadsheetTableByName(this.state.tables, tableIdOrName);
  }

  private resolveTableTarget(
    target: Extract<WorksheetFilterTarget, { kind: "table" }>,
  ): SpreadsheetTable | undefined {
    const table = this.state.tables[target.tableId];
    return table?.sheetId === target.sheetId ? table : undefined;
  }

  private hasActiveTableFilters(sheetId: string): boolean {
    return Object.values(this.state.tables).some((table) =>
      table.sheetId === sheetId
      && !!table.filter
      && this.isTableAutoFilterAvailable(table)
    );
  }

  private isTableAutoFilterAvailable(table: SpreadsheetTable): boolean {
    return normalizeSpreadsheetTableStyleOptions(undefined, table.style).showHeaderRow;
  }

  private getTableAutoFilterTables(
    tables: Record<string, SpreadsheetTable>,
  ): Record<string, SpreadsheetTable> {
    return Object.fromEntries(
      Object.entries(tables).filter(([, table]) => this.isTableAutoFilterAvailable(table)),
    );
  }

  private cloneTable(table: SpreadsheetTable): SpreadsheetTable {
    return cloneSpreadsheetTables({ [table.id]: table })[table.id];
  }

  private getTableWorksheetFilter(table: SpreadsheetTable): WorksheetFilter {
    const bounds = getSpreadsheetTableFilterBounds(table);
    return {
      range: {
        start: { ...bounds.topLeft },
        end: { ...bounds.bottomRight },
        sheet: table.range.sheet,
      },
      criteria: Object.fromEntries(
        Object.entries(table.filter?.criteria ?? {}).map(([col, criterion]) => [
          col,
          cloneFilterCriterion(criterion),
        ]),
      ) as Record<number, WorksheetFilterCriterion>,
      sort: this.cloneFilterSortOptional(table.filter?.sort),
    };
  }

  private setTableFilterFromWorksheetFilter(
    table: SpreadsheetTable,
    filter: WorksheetFilter,
  ): void {
    const nextFilter = this.toTableFilter(filter);
    if (!nextFilter) {
      delete table.filter;
      return;
    }

    table.filter = nextFilter;
  }

  private toTableFilter(filter: WorksheetFilter): SpreadsheetTableFilter | undefined {
    const criteria = Object.fromEntries(
      Object.entries(filter.criteria).map(([col, criterion]) => [
        col,
        cloneFilterCriterion(criterion),
      ]),
    ) as Record<number, WorksheetFilterCriterion>;
    const sort = this.cloneFilterSortOptional(filter.sort);
    if (Object.keys(criteria).length === 0 && !sort) {
      return undefined;
    }

    return {
      criteria,
      ...(sort ? { sort } : {}),
    };
  }

  private cloneFilterSortOptional(
    sort: WorksheetFilterSort | undefined,
  ): WorksheetFilterSort | undefined {
    return sort ? this.cloneFilterSort(sort) : undefined;
  }

  private updateTableFilterSort(
    target: Extract<WorksheetFilterTarget, { kind: "table" }>,
    sort: WorksheetFilterSort,
  ): void {
    this.updateDocument((document) => {
      const targetTable = document.tables[target.tableId];
      if (!targetTable || targetTable.sheetId !== target.sheetId) return;

      targetTable.filter = {
        criteria: Object.fromEntries(
          Object.entries(targetTable.filter?.criteria ?? {}).map(([col, criterion]) => [
            col,
            cloneFilterCriterion(criterion),
          ]),
        ) as Record<number, WorksheetFilterCriterion>,
        sort: this.cloneFilterSort(sort),
      };
    }, { recalc: false, reapplyFilters: false });
  }

  private resolveSheetCoord(sheet: Worksheet | undefined, coord: CellCoord): CellCoord {
    return resolveMergeAnchor(sheet, coord);
  }

  private createSheet(id: string, name: string): Worksheet {
    return {
      id,
      name,
      cells: {},
      borderEdges: {},
      merges: {},
      columnWidths: {},
      rowHeights: {},
      hiddenColumns: {},
      hiddenRows: {},
      filteredRows: {},
      frozenRows: 0,
      frozenColumns: 0,
    };
  }

  private initState(): Pick<
    SpreadsheetDocumentState,
    | "sheets"
    | "sheetOrder"
    | "namedRanges"
    | "tables"
    | "pivotSources"
    | "pivotTables"
    | "sheetObjects"
  > & {
    config?: { rows?: number; cols?: number };
  } {
    const persisted = this.persistence?.load() ?? null;
    if (persisted) {
      if (!this.hasConfiguredLocale) {
        this.locale = persisted.locale ? normalizeLocaleSetting(persisted.locale) : undefined;
      }
      if (!this.hasConfiguredFunctionLanguage) {
        this.functionLanguage = normalizeFunctionLanguageSetting(persisted.functionLanguage);
      }
      if (!this.hasConfiguredDateOrderPreference) {
        this.dateOrderPreference = persisted.dateOrderPreference ?? "browser";
      }
      if (!this.hasConfiguredDecimalSeparator) {
        this.decimalSeparator = normalizeSeparatorSetting(persisted.decimalSeparator);
      }
      if (!this.hasConfiguredThousandsSeparator) {
        this.thousandsSeparator = normalizeSeparatorSetting(persisted.thousandsSeparator);
      }
      if (!this.hasConfiguredCurrencySymbol) {
        this.currencySymbol = normalizeCurrencySetting(persisted.currencySymbol);
      }
      this.customColors = normalizeDocumentCustomColors(persisted.customColors);
      for (const sheet of Object.values(persisted.sheets)) {
        sheet.borderEdges ??= {};
        sheet.merges ??= {};
        sheet.hiddenColumns ??= {};
        sheet.hiddenRows ??= {};
        sheet.filteredRows ??= {};
        normalizeSheetCellFormats(sheet as Worksheet);
        this.normalizeSheetConditionalFormats(sheet as Worksheet, {
          functionRegistry: this.formulaFunctionRegistry,
        });
        for (const cell of Object.values(sheet.cells)) {
          const persistedCell = cell as CellData;
          if (persistedCell.source && persistedCell.source.kind !== "formula") {
            refreshCommittedCellInput(
              persistedCell,
              this.locale,
              this.dateOrderPreference,
              this.decimalSeparator,
              this.functionLanguage,
              this.formulaFunctionRegistry,
            );
            continue;
          }

          parseInput(
            persistedCell,
            this.numericBackend,
            this.locale,
            this.dateOrderPreference,
            this.decimalSeparator,
            this.thousandsSeparator,
            this.functionLanguage,
            "canonical",
            this.formulaFunctionRegistry,
          );
        }
      }
      const restoredSheets = persisted.sheets as Record<string, Worksheet>;
      const restoredTables = cloneSpreadsheetTables(persisted.tables);
      const restoredPivotSources = clonePivotSources(
        persisted.pivotSources,
        persisted.pivotTables,
      );
      const restoredPivotTables = cloneSpreadsheetPivotTables(persisted.pivotTables);
      const restoredSheetObjects = cloneSheetObjects(persisted.sheetObjects);
      this.rebuildFormulaPlan({
        sheets: restoredSheets,
        sheetOrder: persisted.sheetOrder,
        namedRanges: persisted.namedRanges ?? {},
        tables: restoredTables,
      });
      this.formulaRecalcPlan = recalculate(
        restoredSheets,
        persisted.sheetOrder,
        this.numericBackend,
        {
          locale: this.locale,
          dateOrderPreference: this.dateOrderPreference,
          decimalSeparator: this.decimalSeparator,
          thousandsSeparator: this.thousandsSeparator,
          namedRanges: persisted.namedRanges ?? {},
          tables: restoredTables,
          formulaPlan: this.formulaRecalcPlan,
          functionRegistry: this.formulaFunctionRegistry,
        },
      );
      this.reapplyFiltersForDocument({
        sheets: restoredSheets,
        tables: restoredTables,
      });
      this.sheetCounter = persisted.sheetOrder.length;
      return {
        sheets: persisted.sheets as Record<string, Worksheet>,
        sheetOrder: persisted.sheetOrder,
        namedRanges: persisted.namedRanges ?? {},
        tables: restoredTables,
        pivotSources: restoredPivotSources,
        pivotTables: restoredPivotTables,
        sheetObjects: restoredSheetObjects,
        config: persisted.config,
      };
    }

    this.customColors = [];
    const id = this.nextSheetId();
    this.formulaRecalcPlan = createEmptyFormulaRecalcPlan();
    return {
      sheets: { [id]: this.createSheet(id, "Sheet1") },
      sheetOrder: [id],
      namedRanges: {},
      tables: {},
      pivotSources: {},
      pivotTables: {},
      sheetObjects: {},
    };
  }

  private persistState(): void {
    if (!this.persistence) return;
    const {
      sheets,
      sheetOrder,
      namedRanges,
      tables,
      pivotSources,
      pivotTables,
      sheetObjects,
    } = this.state;
    this.persistence.save({
      sheets,
      sheetOrder,
      config: { ...this.state.config },
      namedRanges,
      tables,
      pivotSources,
      pivotTables,
      sheetObjects,
      locale: this.locale,
      functionLanguage: this.functionLanguage,
      dateOrderPreference: this.dateOrderPreference,
      decimalSeparator: this.decimalSeparator,
      thousandsSeparator: this.thousandsSeparator,
      currencySymbol: this.currencySymbol,
      customColors: this.customColors,
    });
  }

  private doRecalc(dirtyRoots?: Iterable<string>): void {
    this.formulaRecalcPlan = recalculate(this.state.sheets, this.state.sheetOrder, this.numericBackend, {
      locale: this.locale,
      dateOrderPreference: this.dateOrderPreference,
      decimalSeparator: this.decimalSeparator,
      thousandsSeparator: this.thousandsSeparator,
      namedRanges: this.state.namedRanges,
      tables: this.state.tables,
      formulaPlan: this.formulaRecalcPlan,
      dirtyRoots,
      functionRegistry: this.formulaFunctionRegistry,
      virtualCellProvider: {
        getCellData: (sheetId, row, col) => (
          this.getPivotGeneratedCellData(sheetId, row, col)
        ),
      },
    });
  }

  getNumericBackend(): NumericBackend {
    return this.numericBackend;
  }

  getLocale(): string | undefined {
    return this.locale;
  }

  getFunctionLanguage(): FormulaLanguageSetting {
    return this.functionLanguage;
  }

  getResolvedFunctionLanguage() {
    return resolveFormulaLocale({
      locale: this.locale,
      functionLanguage: this.functionLanguage,
    });
  }

  getDateOrderPreference(): DateOrderPreference {
    return this.dateOrderPreference;
  }

  getSettings(): SpreadsheetSettings {
    return {
      locale: this.locale ?? normalizeLocaleSetting(undefined),
      functionLanguage: this.functionLanguage,
      dateOrderPreference: this.dateOrderPreference,
      decimalSeparator: this.decimalSeparator,
      thousandsSeparator: this.thousandsSeparator,
      currencySymbol: this.currencySymbol,
    };
  }

  getCustomColors(): string[] {
    return [...this.customColors];
  }

  getFormulaFunctionRegistry(): FormulaFunctionRegistry {
    return this.formulaFunctionRegistry;
  }

  setFormulaFunctionPacks(packs: readonly FormulaFunctionPack[]): void {
    if (
      packs.length === this.formulaFunctionPacks.length
      && packs.every((pack, index) => pack === this.formulaFunctionPacks[index])
    ) {
      return;
    }

    this.formulaFunctionPacks = [...packs];
    this.formulaFunctionRegistry = this.createFormulaFunctionRegistry(this.formulaFunctionPacks);
    this.updateDocument((document) => {
      this.refreshDocumentFormulaRegistry(document);
      this.rebuildFormulaPlan(document);
    }, { formulaPlan: "preserve" });
  }

  rememberCustomColor(color: string): void {
    const nextCustomColors = rememberDocumentCustomColor(this.customColors, color);
    if (
      nextCustomColors.length === this.customColors.length
      && nextCustomColors.every((value, index) => value === this.customColors[index])
    ) {
      return;
    }

    this.customColors = nextCustomColors;
    this.notify();
    this.persistState();
  }

  setSettings(settings: Partial<SpreadsheetSettings>): void {
    const nextLocale = settings.locale === undefined
      ? this.locale
      : normalizeLocaleSetting(settings.locale);
    const nextFunctionLanguage = settings.functionLanguage === undefined
      ? this.functionLanguage
      : normalizeFunctionLanguageSetting(settings.functionLanguage);
    const nextDateOrderPreference = settings.dateOrderPreference ?? this.dateOrderPreference;
    const nextDecimalSeparator = settings.decimalSeparator === undefined
      ? this.decimalSeparator
      : normalizeSeparatorSetting(settings.decimalSeparator);
    const nextThousandsSeparator = settings.thousandsSeparator === undefined
      ? this.thousandsSeparator
      : normalizeSeparatorSetting(settings.thousandsSeparator);
    const nextCurrencySymbol = settings.currencySymbol === undefined
      ? this.currencySymbol
      : normalizeCurrencySetting(settings.currencySymbol);

    if (
      this.locale === nextLocale &&
      this.functionLanguage === nextFunctionLanguage &&
      this.dateOrderPreference === nextDateOrderPreference &&
      this.decimalSeparator === nextDecimalSeparator &&
      this.thousandsSeparator === nextThousandsSeparator &&
      this.currencySymbol === nextCurrencySymbol
    ) {
      return;
    }

    this.locale = nextLocale;
    this.functionLanguage = nextFunctionLanguage;
    this.dateOrderPreference = nextDateOrderPreference;
    this.decimalSeparator = nextDecimalSeparator;
    this.thousandsSeparator = nextThousandsSeparator;
    this.currencySymbol = nextCurrencySymbol;

    this.updateDocument((document) => {
      for (const sheet of Object.values(document.sheets)) {
        for (const cell of Object.values(sheet.cells)) {
          if (!cell.source || cell.source.kind === "text" || cell.source.kind === "formula") {
            continue;
          }

          refreshCommittedCellInput(
            cell,
            nextLocale,
            this.dateOrderPreference,
            this.decimalSeparator,
            this.functionLanguage,
            this.formulaFunctionRegistry,
          );
        }
      }
    }, { formulaPlan: "preserve" });
  }

  setDateOrderPreference(dateOrderPreference: DateOrderPreference): void {
    this.setSettings({ dateOrderPreference });
  }

  private rebuildFormulaPlan(
    document: Pick<SpreadsheetDocumentState, "sheets" | "sheetOrder" | "namedRanges" | "tables">,
  ): void {
    this.formulaRecalcPlan = rebuildFormulaRecalcPlan(
      document.sheets,
      document.sheetOrder,
      document.namedRanges,
      this.formulaFunctionRegistry,
      document.tables,
    );
  }

  private syncFormulaPlanCell(
    document: Pick<SpreadsheetDocumentState, "sheets" | "sheetOrder" | "namedRanges" | "tables">,
    sheetId: string,
    coord: string,
  ): void {
    syncFormulaRecalcPlanCell(
      this.formulaRecalcPlan,
      document.sheets,
      document.sheetOrder,
      document.namedRanges,
      document.tables,
      sheetId,
      coord,
      this.formulaFunctionRegistry,
    );
  }

  private createFormulaFunctionRegistry(
    packs: readonly FormulaFunctionPack[],
  ): FormulaFunctionRegistry {
    return createFormulaFunctionRegistry(packs, {
      includeDefaultPacks: this.includeDefaultFormulaFunctionPacks,
    });
  }

  private refreshDocumentFormulaRegistry(document: SpreadsheetDocumentState): void {
    for (const sheet of Object.values(document.sheets)) {
      normalizeSheetConditionalFormats(sheet, {
        functionRegistry: this.formulaFunctionRegistry,
      });
      for (const cell of Object.values(sheet.cells)) {
        if (!isFormulaInput(cell.input)) continue;
        parseInput(
          cell,
          this.numericBackend,
          this.locale,
          this.dateOrderPreference,
          this.decimalSeparator,
          this.thousandsSeparator,
          this.functionLanguage,
          "canonical",
          this.formulaFunctionRegistry,
        );
      }
    }
  }

  private setAxisHidden(
    sheetId: string,
    axis: "row" | "column",
    start: number,
    count: number,
    hidden: boolean,
  ): boolean {
    const sheet = this.state.sheets[sheetId];
    const limit = axis === "row" ? this.state.config.rows : this.state.config.cols;
    const normalizedCount = Math.max(1, Math.floor(count));
    if (!sheet || start < 0 || start >= limit) return false;

    const hiddenMap = axis === "row" ? (sheet.hiddenRows ?? {}) : (sheet.hiddenColumns ?? {});
    const end = Math.min(limit, start + normalizedCount);

    if (hidden) {
      const effectiveHiddenMap = axis === "row"
        ? { ...hiddenMap, ...(sheet.filteredRows ?? {}) }
        : hiddenMap;
      const visibleInRange = this.countVisibleAxisEntries(effectiveHiddenMap, start, end);
      const visibleTotal = this.countVisibleAxisEntries(effectiveHiddenMap, 0, limit);
      if (visibleInRange === 0 || visibleTotal - visibleInRange <= 0) return false;
    } else {
      let hasHiddenInRange = false;
      for (let index = start; index < end; index += 1) {
        if (hiddenMap[index]) {
          hasHiddenInRange = true;
          break;
        }
      }
      if (!hasHiddenInRange) return false;
    }

    this.updateDocument((document) => {
      const targetSheet = document.sheets[sheetId];
      if (!targetSheet) return;
      const targetHiddenMap = axis === "row"
        ? (targetSheet.hiddenRows ??= {})
        : (targetSheet.hiddenColumns ??= {});

      for (let index = start; index < end; index += 1) {
        if (hidden) {
          targetHiddenMap[index] = true;
        } else {
          delete targetHiddenMap[index];
        }
      }
    }, { recalc: axis === "row" });

    return true;
  }

  private normalizeFilteredRows(
    rows: Iterable<number> | Record<number, boolean>,
  ): Record<number, boolean> {
    const result: Record<number, boolean> = {};
    const limit = this.state.config.rows;
    const iterable = rows as Iterable<number>;

    if (typeof iterable[Symbol.iterator] === "function") {
      for (const row of iterable) {
        if (Number.isInteger(row) && row >= 0 && row < limit) {
          result[row] = true;
        }
      }
      return result;
    }

    for (const [key, hidden] of Object.entries(rows)) {
      const row = Number(key);
      if (hidden && Number.isInteger(row) && row >= 0 && row < limit) {
        result[row] = true;
      }
    }

    return result;
  }

  private hasSpillInRange(sheet: Worksheet, bounds: RectBounds): boolean {
    for (let row = bounds.topLeft.row; row <= bounds.bottomRight.row; row += 1) {
      for (let col = bounds.topLeft.col; col <= bounds.bottomRight.col; col += 1) {
        if (sheet.cells[cellKey(row, col)]?.spill) {
          return true;
        }
      }
    }

    return false;
  }

  private canSortRange(
    sheetId: string,
    sheet: Worksheet,
    bounds: RectBounds,
    sortCol: number,
  ): boolean {
    const { rows, cols } = this.state.config;
    return !(
      bounds.topLeft.row < 0
      || bounds.topLeft.col < 0
      || bounds.bottomRight.row >= rows
      || bounds.bottomRight.col >= cols
      || sortCol < bounds.topLeft.col
      || sortCol > bounds.bottomRight.col
      || bounds.topLeft.row + 1 > bounds.bottomRight.row
      || this.hasPivotGeneratedRegionIntersection(sheetId, bounds)
      || this.hasMergeInRange(sheetId, bounds)
      || this.hasSpillInRange(sheet, bounds)
    );
  }

  private normalizeTableSortKeys(
    table: SpreadsheetTable,
    sortKeys: readonly SpreadsheetTableSortKey[],
  ): SpreadsheetTableSortKey[] {
    const result: SpreadsheetTableSortKey[] = [];
    const seen = new Set<number>();

    for (const sortKey of sortKeys) {
      if (
        !Number.isInteger(sortKey.columnIndex)
        || sortKey.columnIndex < 0
        || sortKey.columnIndex >= table.columns.length
        || (sortKey.order !== "asc" && sortKey.order !== "desc")
        || seen.has(sortKey.columnIndex)
      ) {
        continue;
      }

      seen.add(sortKey.columnIndex);
      result.push({
        columnIndex: sortKey.columnIndex,
        order: sortKey.order,
      });
    }

    return result;
  }

  private getSortableRowIndexes(bounds: RectBounds): number[] {
    const dataStartRow = bounds.topLeft.row + 1;
    return Array.from(
      { length: bounds.bottomRight.row - dataStartRow + 1 },
      (_, index) => dataStartRow + index,
    );
  }

  private reorderRangeRows(
    sheetId: string,
    bounds: RectBounds,
    sourceRows: number[],
    orderedRows: number[],
  ): void {
    const dataStartRow = bounds.topLeft.row + 1;
    this.updateDocument((document) => {
      const targetSheet = document.sheets[sheetId];
      if (!targetSheet) return;

      const rowSnapshots = new Map<number, Map<number, CellData | undefined>>();
      for (const sourceRow of sourceRows) {
        const snapshot = new Map<number, CellData | undefined>();
        for (let col = bounds.topLeft.col; col <= bounds.bottomRight.col; col += 1) {
          const cell = targetSheet.cells[cellKey(sourceRow, col)];
          snapshot.set(col, cell ? this.cloneSortedCell(cell) : undefined);
        }
        rowSnapshots.set(sourceRow, snapshot);
      }

      for (let offset = 0; offset < orderedRows.length; offset += 1) {
        const sourceRow = orderedRows[offset]!;
        const destinationRow = dataStartRow + offset;
        const snapshot = rowSnapshots.get(sourceRow);
        if (!snapshot) continue;

        for (let col = bounds.topLeft.col; col <= bounds.bottomRight.col; col += 1) {
          const key = cellKey(destinationRow, col);
          const sourceCell = snapshot.get(col);
          if (!sourceCell) {
            delete targetSheet.cells[key];
            continue;
          }

          targetSheet.cells[key] = this.prepareSortedCell(
            sourceCell,
            sourceRow,
            destinationRow,
          );
        }
      }

      this.rebuildFormulaPlan(document);
    });
  }

  private cloneSortedCell(cell: CellData): CellData {
    return {
      ...cell,
      format: cloneCellFormat(cell.format),
      source: cell.source ? { ...cell.source } : undefined,
      spill: undefined,
    };
  }

  private prepareSortedCell(
    cell: CellData,
    sourceRow: number,
    destinationRow: number,
  ): CellData {
    const nextCell = this.cloneSortedCell(cell);
    if (!isFormulaInput(nextCell.input) || sourceRow === destinationRow) {
      return nextCell;
    }

    nextCell.input = translateFormulaReferences(
      nextCell.input,
      destinationRow - sourceRow,
      0,
    );
    parseInput(
      nextCell,
      this.numericBackend,
      this.locale,
      this.dateOrderPreference,
      this.decimalSeparator,
      this.thousandsSeparator,
      this.functionLanguage,
      "canonical",
      this.formulaFunctionRegistry,
    );

    return nextCell;
  }

  private createChartDataResolverOptions(
    sheetId: string,
    dataOptions: ChartDataOptions | undefined,
  ): ResolveRangeChartDataOptions | null {
    const sheet = this.state.sheets[sheetId];
    if (!sheet) return null;

    return {
      getCellData: (row, col) => this.getCellData(sheetId, row, col),
      includeColumn: (col) => (
        dataOptions?.includeHiddenColumns !== false || !sheet.hiddenColumns?.[col]
      ),
      includeRow: (row) => (
        (dataOptions?.includeFilteredRows !== false || !sheet.filteredRows?.[row])
        && (dataOptions?.includeHiddenRows !== false || !sheet.hiddenRows?.[row])
      ),
    };
  }

  private resolveRangeChartData(
    source: Extract<ChartDataSource, { kind: "range" }>,
    dataOptions: ChartDataOptions | undefined,
  ): ResolvedChartData | null {
    const options = this.createChartDataResolverOptions(source.sheetId, dataOptions);
    return options ? resolveRangeChartData(source, options) : null;
  }

  private resolveTableChartData(
    source: Extract<ChartDataSource, { kind: "table" }>,
    dataOptions: ChartDataOptions | undefined,
  ): ResolvedChartData | null {
    const table = this.state.tables[source.tableId];
    if (!table) return null;
    const options = this.createChartDataResolverOptions(table.sheetId, dataOptions);
    return options ? resolveTableChartData(source, table, options) : null;
  }

  private resolveNamedRangeChartData(
    source: Extract<ChartDataSource, { kind: "namedRange" }>,
    dataOptions: ChartDataOptions | undefined,
  ): ResolvedChartData | null {
    const namedRange = this.state.namedRanges[normalizeNamedRangeKey(source.name)];
    if (!namedRange) return null;
    const options = this.createChartDataResolverOptions(namedRange.sheetId, dataOptions);
    return options ? resolveNamedRangeChartData(source, namedRange, options) : null;
  }

  private resolveChartSeriesRangeValues(
    reference: ChartRangeReference | undefined,
  ): Pick<ResolvedChartSeries, "valueCells" | "values"> | null {
    if (!reference || !this.state.sheets[reference.sheetId]) return null;
    return resolveChartRangeValues(reference, {
      getCellData: (row, col) => this.getCellData(reference.sheetId, row, col),
    });
  }

  private applyChartConfiguration(
    data: ResolvedChartData,
    chart: ChartSheetObjectSpec,
  ): ResolvedChartData {
    const sourceSeries = data.series.map((series, sourceIndex) => ({
      ...series,
      sourceIndex,
    }));
    const series = chart.series
      ? chart.series.flatMap((spec, seriesIndex) => {
          let source: ResolvedChartSeries | undefined;
          if (spec.sourceIndex !== undefined) {
            source = sourceSeries[spec.sourceIndex];
          } else if (spec.valuesSource) {
            const values = this.resolveChartSeriesRangeValues(spec.valuesSource);
            if (values) {
              source = {
                name: `Series ${seriesIndex + 1}`,
                ...values,
              };
            }
          }
          if (!source) return [];
          const label = spec.nameSource && this.state.sheets[spec.nameSource.sheetId]
            ? resolveChartCellLabel(spec.nameSource, source.name, {
                getCellData: (row, col) => this.getCellData(spec.nameSource!.sheetId, row, col),
              })
            : source.label;
          const xValues = this.resolveChartSeriesRangeValues(spec.xValuesSource);
          const bubbleSizes = this.resolveChartSeriesRangeValues(spec.bubbleSizeSource);
          const color = spec.color
            ?? spec.style?.color
            ?? spec.style?.fill?.color
            ?? spec.style?.line?.color;
          return [{
            ...source,
            ...(spec.axisGroup ? { axisGroup: spec.axisGroup } : {}),
            ...(bubbleSizes
              ? {
                  bubbleSizeCells: bubbleSizes.valueCells,
                  bubbleSizes: bubbleSizes.values,
                }
              : {}),
            ...(spec.chartType ? { chartType: spec.chartType } : {}),
            ...(color ? { color } : {}),
            ...(label ? { label } : {}),
            name: spec.name ?? label?.text ?? source.name,
            ...(xValues
              ? {
                  xValueCells: xValues.valueCells,
                  xValues: xValues.values,
                }
              : {}),
          }];
        })
      : sourceSeries.map((source, sourceIndex) => {
          const style = chart.seriesStyles?.[sourceIndex];
          const color = style?.color ?? style?.fill?.color ?? style?.line?.color;
          return {
            ...source,
            ...(color ? { color } : {}),
          };
        });

    let categoryLabels = data.categoryLabels ?? [];
    if (chart.categorySource && this.state.sheets[chart.categorySource.sheetId]) {
      const resolvedLabels = resolveChartRangeLabels(chart.categorySource, {
        getCellData: (row, col) => this.getCellData(chart.categorySource!.sheetId, row, col),
      });
      if (resolvedLabels && resolvedLabels.length > 0) {
        // Truncate or pad the override to the category count so a label range
        // of any 1-D length is usable.
        categoryLabels = Array.from({ length: data.categories.length }, (_, index) => (
          resolvedLabels[index] ?? {
            fallback: `${index + 1}`,
            kind: "fallback" as const,
            text: `${index + 1}`,
          }
        ));
      }
    }

    return {
      ...data,
      categories: categoryLabels.length > 0
        ? categoryLabels.map((label) => label.text)
        : data.categories,
      categoryLabels,
      mapping: data.mapping
        ? {
            ...data.mapping,
            categoryLabels,
            bubbleSizeCells: series.map((item) => item.bubbleSizeCells ?? []),
            seriesLabels: series.flatMap((item) => item.label ? [item.label] : []),
            valueCells: series.map((item) => item.valueCells ?? []),
            xValueCells: series.map((item) => item.xValueCells ?? []),
          }
        : undefined,
      series,
    };
  }

  private compareCellsForSort(
    left: CellValue,
    right: CellValue,
    order: "asc" | "desc",
    collator: Intl.Collator,
  ): number {
    const leftBlank = left === null || left === "";
    const rightBlank = right === null || right === "";
    if (leftBlank || rightBlank) {
      if (leftBlank && rightBlank) return 0;
      return leftBlank ? 1 : -1;
    }

    const leftRank = this.getSortValueRank(left);
    const rightRank = this.getSortValueRank(right);
    if (leftRank !== rightRank) {
      return leftRank - rightRank;
    }

    let comparison = 0;
    if (typeof left === "boolean" && typeof right === "boolean") {
      comparison = Number(left) - Number(right);
    } else if ((typeof left === "number" || isNumericValue(left)) && (typeof right === "number" || isNumericValue(right))) {
      comparison = this.toSortableNumber(left) - this.toSortableNumber(right);
    } else if (isError(left) && isError(right)) {
      comparison = collator.compare(left.toString(), right.toString());
    } else {
      comparison = collator.compare(this.toSortableText(left), this.toSortableText(right));
    }

    return order === "asc" ? comparison : -comparison;
  }

  private getSortValueRank(value: CellValue): number {
    if (typeof value === "number" || isNumericValue(value)) return 0;
    if (typeof value === "string") return 1;
    if (typeof value === "boolean") return 2;
    if (isError(value)) return 3;
    return 4;
  }

  private toSortableNumber(value: CellValue): number {
    if (typeof value === "number") return value;
    if (isNumericValue(value)) return numericToApproxNumber(value);
    return Number.NaN;
  }

  private toSortableText(value: CellValue): string {
    if (typeof value === "string") return value;
    if (isError(value)) return value.toString();
    return String(value ?? "");
  }

  private normalizeFilterCriteria(
    criteria: Record<number, WorksheetFilterCriterion>,
    bounds: RectBounds,
  ): Record<number, WorksheetFilterCriterion> {
    const result: Record<number, WorksheetFilterCriterion> = {};

    for (const [key, criterion] of Object.entries(criteria)) {
      const col = Number(key);
      if (!Number.isInteger(col) || col < bounds.topLeft.col || col > bounds.bottomRight.col) {
        continue;
      }

      const normalized = this.normalizeFilterCriterion(criterion);
      if (normalized) {
        result[col] = normalized;
      }
    }

    return result;
  }

  private getPreservedFilterSort(
    filter: WorksheetFilter | undefined,
    bounds: RectBounds,
  ): WorksheetFilterSort | undefined {
    if (!filter || !this.filterMatchesBounds(filter, bounds)) {
      return undefined;
    }

    return this.normalizeFilterSort(filter.sort, bounds);
  }

  private getFilterSortForBounds(
    filter: WorksheetFilter | undefined,
    bounds: RectBounds,
  ): WorksheetFilterSort | undefined {
    return this.getPreservedFilterSort(filter, bounds);
  }

  private updateFilterSort(
    sheetId: string,
    bounds: RectBounds,
    sort: WorksheetFilterSort | undefined,
  ): void {
    if (!sort) return;

    this.updateDocument((document) => {
      const targetSheet = document.sheets[sheetId];
      if (!targetSheet?.filters) return;

      if (!this.filterMatchesBounds(targetSheet.filters, bounds)) {
        return;
      }

      targetSheet.filters = {
        ...targetSheet.filters,
        sort: this.cloneFilterSort(sort),
      };
    }, { recalc: false, reapplyFilters: false });
  }

  private cloneFilterSort(sort: WorksheetFilterSort): WorksheetFilterSort {
    return sort.kind === "value"
      ? { ...sort }
      : { ...sort, ...(sort.color ? { color: sort.color } : {}) };
  }

  private normalizeFilterSort(
    sort: WorksheetFilterSort | undefined,
    bounds: RectBounds,
  ): WorksheetFilterSort | undefined {
    if (!sort) return undefined;
    if (
      !Number.isInteger(sort.col)
      || sort.col < bounds.topLeft.col
      || sort.col > bounds.bottomRight.col
    ) {
      return undefined;
    }

    if (sort.kind === "value") {
      return {
        kind: "value",
        col: sort.col,
        order: sort.order,
      };
    }

    if (sort.target !== "bgColor" && sort.target !== "textColor") {
      return undefined;
    }

    const normalizedColor = normalizeWorksheetColor(sort.color);
    return {
      kind: "color",
      col: sort.col,
      target: sort.target,
      ...(normalizedColor ? { color: normalizedColor } : {}),
    };
  }

  private filterMatchesBounds(
    filter: WorksheetFilter | undefined,
    bounds: RectBounds,
  ): boolean {
    if (!filter) return false;
    const filterBounds = normalizeBounds(filter.range);
    return filterBounds.topLeft.row === bounds.topLeft.row
      && filterBounds.topLeft.col === bounds.topLeft.col
      && filterBounds.bottomRight.row === bounds.bottomRight.row
      && filterBounds.bottomRight.col === bounds.bottomRight.col;
  }

  private normalizeFilterCriterion(
    criterion: WorksheetFilterCriterion,
  ): WorksheetFilterCriterion | null {
    switch (criterion.type) {
      case "blank":
      case "nonBlank":
        return { type: criterion.type };
      case "equals":
      case "notEquals":
      case "contains":
      case "notContains":
      case "beginsWith":
      case "notBeginsWith":
      case "endsWith":
      case "notEndsWith":
        if (typeof criterion.value === "number" && !Number.isFinite(criterion.value)) {
          return null;
        }
        return { type: criterion.type, value: criterion.value };
      case "greaterThan":
      case "greaterThanOrEqual":
      case "lessThan":
      case "lessThanOrEqual":
      case "dateEquals":
      case "dateNotEquals":
      case "dateBefore":
      case "dateOnOrBefore":
      case "dateAfter":
      case "dateOnOrAfter":
        return Number.isFinite(criterion.value)
          ? { type: criterion.type, value: criterion.value }
          : null;
      case "color": {
        if (criterion.target !== "bgColor" && criterion.target !== "textColor") {
          return null;
        }

        const normalizedColor = normalizeWorksheetColor(criterion.color);
        return {
          type: "color",
          target: criterion.target,
          ...(normalizedColor ? { color: normalizedColor } : {}),
        };
      }
      case "oneOf": {
        const normalizedValues = criterion.values
          .filter((value) => typeof value !== "number" || Number.isFinite(value))
          .sort((left, right) => getWorksheetFilterValueKey(left).localeCompare(getWorksheetFilterValueKey(right)));

        const dedupedValues = normalizedValues.filter((value, index) =>
          index === 0 || getWorksheetFilterValueKey(value) !== getWorksheetFilterValueKey(normalizedValues[index - 1]),
        );
        if (dedupedValues.length === 0 && !criterion.includeBlank) {
          return null;
        }

        return {
          type: "oneOf",
          values: dedupedValues,
          includeBlank: criterion.includeBlank ? true : undefined,
        };
      }
      case "compound": {
        const left = this.normalizeFilterCriterion(criterion.criteria[0]);
        const right = this.normalizeFilterCriterion(criterion.criteria[1]);
        if (!left || !right || left.type === "oneOf" || right.type === "oneOf" || left.type === "compound" || right.type === "compound") {
          return null;
        }

        return {
          type: "compound",
          operator: criterion.operator,
          criteria: [left, right],
        };
      }
    }
  }

  private filtersEqual(
    left: Worksheet["filters"] | undefined,
    right: Worksheet["filters"] | undefined,
  ): boolean {
    if (!left || !right) return left === right;
    const leftBounds = normalizeBounds(left.range);
    const rightBounds = normalizeBounds(right.range);
    if (
      leftBounds.topLeft.row !== rightBounds.topLeft.row
      || leftBounds.topLeft.col !== rightBounds.topLeft.col
      || leftBounds.bottomRight.row !== rightBounds.bottomRight.row
      || leftBounds.bottomRight.col !== rightBounds.bottomRight.col
    ) {
      return false;
    }

    if (!this.filterSortsEqual(left.sort, right.sort)) {
      return false;
    }

    const leftKeys = Object.keys(left.criteria).sort((a, b) => Number(a) - Number(b));
    const rightKeys = Object.keys(right.criteria).sort((a, b) => Number(a) - Number(b));
    if (leftKeys.length !== rightKeys.length) return false;

    return leftKeys.every((key, index) => {
      if (key !== rightKeys[index]) return false;
      return this.filterCriteriaEqual(left.criteria[Number(key)], right.criteria[Number(key)]);
    });
  }

  private filterCriteriaEqual(
    left: WorksheetFilterCriterion | undefined,
    right: WorksheetFilterCriterion | undefined,
  ): boolean {
    return worksheetFilterCriteriaEqual(left, right);
  }

  private tableStyleOptionsEqual(
    left: SpreadsheetTableStyleOptions,
    right: SpreadsheetTableStyleOptions,
  ): boolean {
    return (
      left.showHeaderRow === right.showHeaderRow
      && left.showFilterButtons === right.showFilterButtons
      && left.bandedRows === right.bandedRows
      && left.bandedColumns === right.bandedColumns
      && left.firstColumn === right.firstColumn
      && left.lastColumn === right.lastColumn
    );
  }

  private filterSortsEqual(
    left: WorksheetFilterSort | undefined,
    right: WorksheetFilterSort | undefined,
  ): boolean {
    if (!left || !right) return left === right;
    if (left.kind !== right.kind || left.col !== right.col) return false;
    if (left.kind === "value" && right.kind === "value") {
      return left.order === right.order;
    }
    if (left.kind === "color" && right.kind === "color") {
      return left.target === right.target
        && normalizeWorksheetColor(left.color) === normalizeWorksheetColor(right.color);
    }
    return false;
  }

  private evaluateFilterRegionsForSheet(
    sheet: Worksheet,
    tables: Record<string, SpreadsheetTable> = this.state.tables,
  ): Record<number, boolean> {
    return evaluateWorksheetFilterRegions(
      sheet,
      getWorksheetFilterRegionsForSheet(sheet, this.getTableAutoFilterTables(tables)),
    );
  }

  private reapplyFiltersForDocument(document: Pick<SpreadsheetDocumentState, "sheets" | "tables">): boolean {
    let changed = false;
    const tables = this.getTableAutoFilterTables(document.tables);
    for (const sheet of Object.values(document.sheets)) {
      const regions = getWorksheetFilterRegionsForSheet(sheet, tables);
      if (regions.length === 0) continue;

      const nextFilteredRows = evaluateWorksheetFilterRegions(sheet, regions);
      if (this.axisMapsEqual(sheet.filteredRows, nextFilteredRows)) continue;
      sheet.filteredRows = nextFilteredRows;
      changed = true;
    }
    return changed;
  }

  private axisMapsEqual(
    left: Record<number, boolean> | undefined,
    right: Record<number, boolean> | undefined,
  ): boolean {
    const leftKeys = this.trueAxisKeys(left);
    const rightKeys = this.trueAxisKeys(right);
    if (leftKeys.length !== rightKeys.length) return false;
    return leftKeys.every((key, index) => key === rightKeys[index]);
  }

  private trueAxisKeys(map: Record<number, boolean> | undefined): string[] {
    return Object.entries(map ?? {})
      .filter(([, hidden]) => hidden)
      .map(([key]) => String(Number(key)))
      .sort((a, b) => Number(a) - Number(b));
  }

  private countVisibleAxisEntries(
    hiddenMap: Record<number, boolean>,
    start: number,
    end: number,
  ): number {
    let visible = 0;
    for (let index = start; index < end; index += 1) {
      if (!hiddenMap[index]) {
        visible += 1;
      }
    }
    return visible;
  }

  private normalizeConditionalFormatRule(
    input: ConditionalFormatRuleInput,
    fallbackPriority = 0,
    options: ConditionalFormatNormalizationOptions = {
      functionRegistry: this.formulaFunctionRegistry,
    },
  ): ConditionalFormatRule | null {
    return normalizeConditionalFormatRule(input, fallbackPriority, options);
  }

  private normalizeConditionalFormatRules(
    rules: ConditionalFormatRule[] | undefined,
    options: ConditionalFormatNormalizationOptions = {
      functionRegistry: this.formulaFunctionRegistry,
    },
  ): ConditionalFormatRule[] {
    return normalizeConditionalFormatRules(rules, options);
  }

  private normalizeSheetConditionalFormats(
    sheet: Worksheet,
    options: ConditionalFormatNormalizationOptions = {
      functionRegistry: this.formulaFunctionRegistry,
    },
  ): void {
    normalizeSheetConditionalFormats(sheet, options);
  }

  private syncNextBorderWriteOrder(): void {
    let maxOrder = 0;
    for (const sheet of Object.values(this.state.sheets)) {
      for (const edge of Object.values(sheet.borderEdges)) {
        const normalized = normalizeBorderEdge(edge);
        maxOrder = Math.max(
          maxOrder,
          normalized.start?.order ?? 0,
          normalized.end?.order ?? 0,
        );
      }
    }
    this.nextBorderWriteOrder = maxOrder + 1;
  }

  private nextConditionalFormatRuleId(): string {
    this.conditionalFormatCounter += 1;
    return `cf-${this.conditionalFormatCounter}`;
  }

  private syncConditionalFormatCounter(): void {
    let maxId = 0;
    for (const sheet of Object.values(this.state.sheets)) {
      for (const rule of sheet.conditionalFormats ?? []) {
        const match = rule.id.match(/^cf-(\d+)$/);
        if (!match) continue;
        maxId = Math.max(maxId, Number.parseInt(match[1], 10));
      }
    }
    this.conditionalFormatCounter = Math.max(this.conditionalFormatCounter, maxId);
  }

  private syncTableCounter(): void {
    let maxId = 0;
    for (const table of Object.values(this.state.tables)) {
      const match = table.id.match(/^table_(\d+)$/);
      if (!match) continue;
      maxId = Math.max(maxId, Number.parseInt(match[1], 10));
    }
    this.tableCounter = Math.max(this.tableCounter, maxId);
  }

  private syncPivotTableCounter(): void {
    let maxId = 0;
    for (const pivotTable of Object.values(this.state.pivotTables)) {
      const match = pivotTable.id.match(/^pivot-table-(\d+)$/);
      if (!match) continue;
      maxId = Math.max(maxId, Number.parseInt(match[1], 10));
    }
    this.pivotTableCounter = Math.max(this.pivotTableCounter, maxId);
  }

  private nextSheetObjectId(): string {
    this.sheetObjectCounter += 1;
    return `sheet-object-${this.sheetObjectCounter}`;
  }

  private syncSheetObjectCounter(): void {
    let maxId = 0;
    for (const object of Object.values(this.state.sheetObjects)) {
      const match = object.id.match(/^sheet-object-(\d+)$/);
      if (!match) continue;
      maxId = Math.max(maxId, Number.parseInt(match[1], 10));
    }
    this.sheetObjectCounter = Math.max(this.sheetObjectCounter, maxId);
  }

  private getNextSheetObjectZIndex(sheetId: string): number {
    let maxZIndex = 0;
    for (const object of Object.values(this.state.sheetObjects)) {
      if (object.sheetId !== sheetId) continue;
      maxZIndex = Math.max(maxZIndex, object.zIndex);
    }
    return maxZIndex + 1;
  }
}
