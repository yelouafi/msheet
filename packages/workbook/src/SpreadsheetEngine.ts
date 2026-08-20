import type {
  BorderStyle,
  CellCoord,
  CellData,
  CellFormat,
  CellHyperlink,
  CellRange,
  CellSource,
  CellValue,
  ChartDataSource,
  ChartDataOptions,
  ChartCellReference,
  ChartRangeReference,
  ChartSheetObjectSpec,
  ChartType,
  ConditionalFormatRule,
  ConditionalFormatPivotScope,
  DataValidationListSource,
  DataValidationComparisonOperator,
  DataValidationOperand,
  DataValidationNumericMode,
  DataValidationPresentation,
  DataValidationMessage,
  DataValidationRule,
  DataValidationInvalidBehavior,
  NamedRange,
  NamedRangeScope,
  PivotSlicerSheetObjectSpec,
  PivotTimelineLevel,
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
  WorksheetOutlineAxis,
  WorksheetOutlineGroup,
  WorksheetPrintSettings,
  WorksheetProtection,
  WorksheetVisibility,
} from "@msheet/core/types";
import {
  areBoundsEqual,
  boundsToRegion,
  doBoundsIntersect,
  normalizeBounds,
  type RectBounds,
} from "@msheet/core/bounds";
import { cellKey, colToLetter } from "@msheet/core/cell-address";
import { coalesceSelectionRanges } from "@msheet/core/selection";
import { ErrorType, SpreadsheetError, isError } from "@msheet/core/errors";
import { DEFAULT_COLS, DEFAULT_ROWS, MIN_ROW_HEIGHT } from "@msheet/core/spreadsheet-defaults";
import { parseTemporalInput } from "@msheet/core/temporal";
import {
  canWorksheetOutlineGroupsCoexist,
  cloneWorksheetOutlineGroups,
  getWorksheetEffectiveHiddenColumns,
  getWorksheetEffectiveHiddenRows,
  getWorksheetOutlineGroupLevel,
  getWorksheetOutlineGroups,
  isWorksheetOutlineIndexHidden,
  normalizeWorksheetOutlineGroups,
  sortWorksheetOutlineGroups,
} from "@msheet/core/worksheet-outline";
import type { SpreadsheetDocumentState } from "./document-state";
import {
  createEmptyFormulaRecalcPlan,
  createCellDataFromInput,
  type FormulaRecalcPlan,
  parseInput,
  recalculate,
  rebuildFormulaRecalcPlan,
  syncFormulaRecalcPlanCell,
} from "./recalc";
import {
  type CellRangeSnapshot,
  type DocumentSnapshot,
  cloneDocument,
  cloneDocumentCell,
  cloneWorksheet,
} from "./document-snapshot";
import {
  getPreparedCellInput,
  PREPARED_CELL_INPUT_KIND,
  type PreparedCellInputBatch,
} from "./prepared-cell-input";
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
  normalizeDocumentColor,
  normalizeDocumentCustomColors,
  rememberDocumentCustomColor,
} from "@msheet/core/document-colors";
import {
  createFormulaFunctionRegistry,
  FormulaFunctionRegistry,
  buildCommittedCellInput,
  canonicalizeFormulaInput,
  getFormulaExpression,
  invalidateSheetRefsInFormula,
  invalidateTableColumnRefsInFormula,
  isFormulaInput,
  refreshCommittedCellInput,
  renameNamedRangeQualifierRefsInFormula,
  renameNamedRangeRefsInFormula,
  renameTableColumnRefsInFormula,
  renameSheetRefsInFormula,
  renameTableRefsInFormula,
} from "@msheet/formula-language";
import { parse as parseFormula } from "@msheet/formula/parser";
import { tokenize as tokenizeFormula } from "@msheet/formula/tokenizer";
import type { FormulaFunctionPack } from "@msheet/formula/function-pack";
import type { FormulaPivotDataRequest } from "@msheet/formula/eval-context";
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
  getNamedRangeScope,
  getNamedRangeStorageKey,
  isValidNamedRangeName,
  normalizeNamedRangeKey,
  resolveNamedRange,
  type DefinedNameFormulaInput,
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
  resolvePivotTableResultChartData,
  resolveRangeChartData,
  resolveTableChartData,
  type ResolveRangeChartDataOptions,
} from "./chart-data-resolver";
import {
  clonePivotSource,
  clonePivotSources,
  clonePivotDefinition,
  cloneSpreadsheetPivotTable,
  createPersistedSpreadsheetPivotTables,
  createPivotGeneratedRegion,
  restorePersistedSpreadsheetPivotTables,
  resolvePivotSource as resolvePivotSourceData,
  synchronousPivotComputationExecutor,
  type CreatePivotTableInput,
  type PivotComputationExecutor,
  type PivotDataQuery,
  type PivotDataQueryResult,
  type PivotDrillThroughResult,
  type PivotDefinition,
  type PivotFilter,
  type PivotRangeSource,
  type PivotRefreshError,
  type PivotRefreshPolicy,
  type PivotSlicerItemFilter,
  type PivotSource,
  type PivotSourceFieldKind,
  type PivotSourceId,
  type PivotSourceUpdateResult,
  type PivotTableDestination,
  type PivotTableId,
  type PivotTableRefreshResult,
  type PivotTableRefreshAllResult,
  type PivotTableRefreshAllTask,
  type PivotTableRefreshTask,
  type PivotTableResultState,
  type PivotTableResultWindow,
  type PivotTableResultWindowQuery,
  type PersistedSpreadsheetPivotTableV6,
  type ResolvedPivotSource,
  type SpreadsheetPivotTable,
} from "./pivot";
import {
  clonePivotCellValue,
  createPivotCellValueKey,
} from "./pivot/value";
import {
  resolvePivotChartData,
} from "./pivot/pivot-chart-data";
import {
  PivotTableOrchestrator,
  type PivotGeneratedCellMatch,
  type PivotSourceDirtiness,
} from "./pivot/orchestrator";
import { isPivotPlacementError } from "./pivot/placement";
import type { NumericBackend } from "@msheet/core/numeric";
import {
  isNumericValue,
  numberBackend,
  numericToApproxNumber,
  parseNumericInputWithSeparators,
} from "@msheet/core/numeric";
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
import {
  rewriteFormulaReferencesForMove,
  translateFormulaReferences,
} from "@msheet/formula-language";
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
  getWorksheetCurrentRegionWithinCellLimit,
  getWorksheetLastUsedCell,
  getWorksheetUsedRange,
  type SpreadsheetSpecialCellOptions,
  type SpreadsheetSpecialCellKind,
  type WorksheetCurrentRegionWithinCellLimitResult,
} from "./regions";
import {
  createWorkbookFillPlan,
  createWorkbookFillValidationPlan,
  type WorkbookFillOptions,
} from "./fill";
import {
  cloneWorksheetPrintSettings,
  DEFAULT_WORKSHEET_PRINT_SETTINGS,
  normalizeWorksheetPrintSettings,
} from "./print-settings";
import {
  cloneWorksheetProtection,
  normalizeWorksheetProtection,
} from "./protection";
import {
  getDataValidationRuleForCoord,
  isValidDataValidationLiteralOperandValue,
  normalizeDataValidationRule,
  normalizeDataValidationRules,
  resolveDataValidationSource,
  validateDataValidationInput,
  subtractDataValidationRuleRanges,
  type DataValidationCheckResult,
  type DataValidationSourceError,
  type DataValidationSourceResolution,
  type DataValidationRuleInput,
} from "./data-validation";
import {
  evaluateDataValidationCustomFormula,
  evaluateDataValidationNumericOperand,
  normalizeDataValidationFormulaOperandInput,
} from "./data-validation-formula";

export interface PersistenceAdapter {
  load(): WorkbookDocument | null;
  save(state: WorkbookDocument): void;
  /**
   * Optionally defers creation of a detached persistence snapshot until the
   * adapter is ready to save it. Adapters that debounce writes can use this to
   * avoid cloning the whole workbook for superseded saves.
   */
  scheduleSave?(createState: () => WorkbookDocument): void;
}

/**
 * Canonical, format-neutral durable representation of a workbook.
 *
 * File-format packages translate to and from this document. The workbook
 * engine deliberately does not know which external format supplied it.
 */
export interface WorkbookDocument {
  sheets: Record<string, Worksheet>;
  sheetOrder: string[];
  config?: { rows?: number; cols?: number };
  namedRanges?: Record<string, NamedRange>;
  tables?: Record<string, SpreadsheetTable>;
  pivotSources?: Record<PivotSourceId, PivotSource>;
  pivotTables?: Record<PivotTableId, PersistedSpreadsheetPivotTableV6>;
  sheetObjects?: Record<string, SheetObject>;
  locale?: string;
  functionLanguage?: FormulaLanguageSetting;
  dateOrderPreference?: DateOrderPreference;
  decimalSeparator?: string;
  thousandsSeparator?: string;
  currencySymbol?: string;
  customColors?: string[];
}

/** @deprecated Use WorkbookDocument. */
export type PersistedState = WorkbookDocument;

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
  pivotComputationExecutor?: PivotComputationExecutor;
  /** Current workbook identity used by workbook-qualified defined names. */
  workbookName?: string;
}

function normalizeWorkbookSheetMetadata(
  sheets: Record<string, Worksheet>,
  sheetOrder: readonly string[],
  config: { rows: number; cols: number } = {
    rows: DEFAULT_ROWS,
    cols: DEFAULT_COLS,
  },
): void {
  for (const sheet of Object.values(sheets)) {
    sheet.visibility = sheet.visibility === "hidden" ? "hidden" : "visible";
    sheet.showGridlines = sheet.showGridlines !== false;
    const tabColor = normalizeDocumentColor(sheet.tabColor);
    if (tabColor) sheet.tabColor = tabColor;
    else delete sheet.tabColor;
    sheet.rowGroups = normalizeWorksheetOutlineGroups(
      sheet.rowGroups,
      normalizeGridDimension(sheet.gridRows, config.rows),
    );
    sheet.columnGroups = normalizeWorksheetOutlineGroups(
      sheet.columnGroups,
      normalizeGridDimension(sheet.gridCols, config.cols),
    );
  }
  if (sheetOrder.some((sheetId) => sheets[sheetId]?.visibility !== "hidden")) return;
  const firstSheet = sheets[sheetOrder[0] ?? ""];
  if (firstSheet) firstSheet.visibility = "visible";
}

function normalizeGridDimension(value: number | undefined, fallback: number): number {
  if (typeof value !== "number" || !Number.isFinite(value)) return fallback;
  return Math.max(1, Math.floor(value));
}

function cloneCellHyperlink(hyperlink: CellHyperlink): CellHyperlink {
  return hyperlink.kind === "range"
    ? {
        ...hyperlink,
        range: {
          start: { ...hyperlink.range.start },
          end: { ...hyperlink.range.end },
        },
      }
    : { ...hyperlink };
}

function applyCellWriteHyperlink(
  cell: CellData,
  previous: CellData | undefined,
  write: CellContentWriteBase,
): CellData {
  const hyperlink = Object.prototype.hasOwnProperty.call(write, "hyperlink")
    ? write.hyperlink
    : previous?.hyperlink;
  if (hyperlink) cell.hyperlink = cloneCellHyperlink(hyperlink);
  return cell;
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

interface CellContentWriteBase extends CellWriteBase {
  /** Omitted preserves the destination link; null explicitly clears it. */
  hyperlink?: CellHyperlink | null;
}

export type CellWrite =
  | (CellContentWriteBase & {
      kind: "input";
      input: string;
      format?: CellFormat | undefined;
      formulaMode?: "user" | "canonical";
    })
  | (CellContentWriteBase & {
      kind: "literal-value";
      input: string;
      value: CellValue;
      source?: Exclude<CellSource, { kind: "formula" }> | undefined;
      format?: CellFormat | undefined;
    })
  | (CellContentWriteBase & {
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

export interface DataValidationListRuleInput {
  ranges: readonly SelectionRange[];
  source?: DataValidationListSource;
  /** Legacy literal-list input. Prefer source: { kind: "literal", values }. */
  values?: readonly string[];
  invalidBehavior?: DataValidationInvalidBehavior;
  allowBlank?: boolean;
  inputMessage?: DataValidationMessage;
  errorMessage?: DataValidationMessage;
}

export interface DataValidationBooleanRuleInput {
  ranges: readonly SelectionRange[];
  presentation?: DataValidationPresentation;
  invalidBehavior?: DataValidationInvalidBehavior;
  allowBlank?: boolean;
  inputMessage?: DataValidationMessage;
  errorMessage?: DataValidationMessage;
}

export interface DataValidationNumericRuleInput {
  ranges: readonly SelectionRange[];
  /** Preserved by clipping/move operations; ordinary authoring defaults to the first range. */
  formulaAnchor?: CellCoord;
  mode: DataValidationNumericMode;
  operator: DataValidationComparisonOperator;
  operand: DataValidationOperand | number | string;
  operand2?: DataValidationOperand | number | string;
  invalidBehavior?: DataValidationInvalidBehavior;
  allowBlank?: boolean;
  inputMessage?: DataValidationMessage;
  errorMessage?: DataValidationMessage;
}

export interface DataValidationCustomFormulaRuleInput {
  ranges: readonly SelectionRange[];
  /** Preserved by clipping/move operations; ordinary authoring defaults to the first range. */
  formulaAnchor?: CellCoord;
  formula: string;
  invalidBehavior?: DataValidationInvalidBehavior;
  allowBlank?: boolean;
  inputMessage?: DataValidationMessage;
  errorMessage?: DataValidationMessage;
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

export interface SpreadsheetRangeRemoveDuplicatesOptions {
  hasHeaders?: boolean;
}

export interface SpreadsheetRangeRemoveDuplicatesResult {
  range: SelectionRange;
  removedRowCount: number;
  uniqueRowCount: number;
}

export type SpreadsheetTrimWhitespaceResult = CellWriteResult & {
  changedCellCount: number;
  scannedCellCount: number;
};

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

interface PivotComputationTaskHandle {
  cancel(): void;
  result: Promise<unknown>;
}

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

export interface DataValidationError {
  code: "dataValidation";
  message: string;
  sheetId: string;
  coord: CellCoord;
  ruleId: string;
  behavior: DataValidationInvalidBehavior;
  conditionKind?: "list" | "boolean" | "number" | "customFormula";
  messageCode?: DataValidationMessageCode;
  sourceError?: DataValidationSourceError;
}

export type DataValidationMessageCode =
  | "booleanError"
  | "booleanWarning"
  | "wholeNumberError"
  | "wholeNumberWarning"
  | "decimalError"
  | "decimalWarning"
  | "dateError"
  | "dateWarning"
  | "timeError"
  | "timeWarning"
  | "textLengthError"
  | "textLengthWarning"
  | "customFormulaError"
  | "customFormulaWarning";

export interface DataValidationWarning {
  code: "dataValidationWarning";
  message: string;
  sheetId: string;
  coord: CellCoord;
  ruleId: string;
  behavior: "warn";
  conditionKind?: "list" | "boolean" | "number" | "customFormula";
  messageCode?: DataValidationMessageCode;
  sourceError?: DataValidationSourceError;
}

function getDefaultNumericDataValidationFeedback(
  mode: DataValidationNumericMode,
  kind: "error" | "warning",
): { message: string; messageCode: DataValidationMessageCode } {
  if (kind === "error") {
    switch (mode) {
      case "wholeNumber":
        return {
          message: "Enter a whole number that meets the validation rule.",
          messageCode: "wholeNumberError",
        };
      case "decimal":
        return {
          message: "Enter a number that meets the validation rule.",
          messageCode: "decimalError",
        };
      case "date":
        return {
          message: "Enter a date that meets the validation rule.",
          messageCode: "dateError",
        };
      case "time":
        return {
          message: "Enter a time that meets the validation rule.",
          messageCode: "timeError",
        };
      case "textLength":
        return {
          message: "Enter text with a valid length.",
          messageCode: "textLengthError",
        };
    }
  }

  switch (mode) {
    case "wholeNumber":
      return {
        message: "This value is not a whole number allowed by the validation rule.",
        messageCode: "wholeNumberWarning",
      };
    case "decimal":
      return {
        message: "This value is not allowed by the numeric validation rule.",
        messageCode: "decimalWarning",
      };
    case "date":
      return {
        message: "This value is not a date allowed by the validation rule.",
        messageCode: "dateWarning",
      };
    case "time":
      return {
        message: "This value is not a time allowed by the validation rule.",
        messageCode: "timeWarning",
      };
    case "textLength":
      return {
        message: "This text does not meet the length validation rule.",
        messageCode: "textLengthWarning",
      };
  }
}

export type CellWriteResult =
  | {
      ok: true;
      warning?: DataValidationWarning;
      warnings?: DataValidationWarning[];
    }
  | {
      ok: false;
      error: PivotProtectedCellError | DataValidationError;
    };

export type WorkbookFillResult = CellWriteResult & {
  changed: boolean;
  changedCount: number;
};

export type WorkbookCellInsertShift = "down" | "right";
export type WorkbookCellDeleteShift = "up" | "left";

export interface PreparedCellInputBatchTask {
  /** Builds at most `maxCells` detached cells and reports whether staging is complete. */
  prepareNext(maxCells: number): boolean;
  /** Atomically commits the staged batch, completing any remaining staging first. */
  commit(): CellWriteResult;
}

interface DocumentMutationOptions extends WriteCellsOptions {
  dirtyFormulaRoots?: Iterable<string>;
  dirtyPivotSourceCells?: Iterable<string>;
  dirtyPivotSourceRanges?: readonly {
    sheetId: string;
    range: CellRange;
  }[];
  dirtyPivotSourceTableIds?: Iterable<string>;
  invalidateAllPivotSources?: boolean;
  refreshAutomaticPivotSources?: boolean;
}

const MIN_BULK_CELL_WRITE_COUNT = 64;
const MAX_BATCH_PARSE_CACHE_SIZE = 16_384;
const MAX_TRIM_WHITESPACE_CELLS = 100_000;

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

interface TableColumnRename {
  oldName: string;
  newName: string;
}

interface DeletedTableColumnInvalidation {
  tableId: string;
  tableName: string;
  columnNames: string[];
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

function createPreparedLiteralCellData(
  batch: PreparedCellInputBatch,
  index: number,
): CellData {
  const input = getPreparedCellInput(batch, index);
  const kind = batch.kinds[index];
  const format = cloneCellFormat(batch.formats[index]);
  const formatPatch = format ? { format } : {};
  if (kind === PREPARED_CELL_INPUT_KIND.number) {
    return {
      input,
      value: { kind: "number", value: batch.numericValues[index] ?? 0 },
      source: {
        kind: "number",
        fractionDigits: batch.fractionDigits[index] ?? 0,
        isPercent: batch.sourceFlags[index] === 1,
      },
      ...formatPatch,
    };
  }
  if (kind === PREPARED_CELL_INPUT_KIND.boolean) {
    return {
      input,
      value: batch.sourceFlags[index] === 1,
      source: { kind: "boolean" },
      ...formatPatch,
    };
  }
  if (kind === PREPARED_CELL_INPUT_KIND.temporal) {
    const temporalKindCode = batch.temporalKinds[index];
    return {
      input,
      value: { kind: "number", value: batch.numericValues[index] ?? 0 },
      source: {
        kind: "temporal",
        temporalKind: temporalKindCode === 1
          ? "date"
          : temporalKindCode === 2
            ? "time"
            : "date-time",
      },
      ...formatPatch,
    };
  }
  return {
    input,
    value: input,
    source: { kind: "text" },
    ...formatPatch,
  };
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

function renameNamedRangeFormulaOperand<T>(
  operand: T,
  rewriteFormula: (formula: string) => string,
): T {
  if (typeof operand !== "object" || operand === null) return operand;
  const candidate = operand as { kind?: unknown; formula?: unknown };
  if (candidate.kind !== "formula" || typeof candidate.formula !== "string") {
    return operand;
  }
  return {
    ...candidate,
    formula: rewriteFormula(candidate.formula),
  } as T;
}

function renameNamedRangeInConditionalFormatCondition(
  condition: ConditionalFormatRule["condition"],
  rewriteFormula: (formula: string) => string,
): ConditionalFormatRule["condition"] {
  const renamed = { ...condition } as ConditionalFormatRule["condition"];
  switch (renamed.type) {
    case "cellValue":
      renamed.value = renameNamedRangeFormulaOperand(renamed.value, rewriteFormula);
      if ("value2" in renamed) {
        renamed.value2 = renameNamedRangeFormulaOperand(renamed.value2, rewriteFormula);
      }
      return renamed;
    case "text":
      renamed.value = renameNamedRangeFormulaOperand(renamed.value, rewriteFormula);
      return renamed;
    case "colorScale":
      for (const key of ["min", "mid", "max"] as const) {
        const stop = renamed[key];
        if (stop?.type === "formula") {
          renamed[key] = {
            ...stop,
            value: renameNamedRangeFormulaOperand(stop.value, rewriteFormula),
          };
        }
      }
      return renamed;
    case "dataBar":
      for (const key of ["min", "max"] as const) {
        const stop = renamed[key];
        if (stop?.type === "formula") {
          renamed[key] = {
            ...stop,
            value: renameNamedRangeFormulaOperand(stop.value, rewriteFormula),
          };
        }
      }
      return renamed;
    case "formula":
      renamed.formula = rewriteFormula(renamed.formula);
      return renamed;
    case "date":
      if ("value" in renamed) {
        renamed.value = renameNamedRangeFormulaOperand(renamed.value, rewriteFormula);
      }
      return renamed;
    case "blank":
    case "error":
    case "duplicateValues":
    case "rankedValues":
    case "averageValues":
      return renamed;
  }
}

function rewriteFormulaOperand<T>(
  operand: T,
  rewriteFormula: (formula: string) => string,
): T {
  if (typeof operand !== "object" || operand === null) return operand;
  const candidate = operand as { kind?: unknown; formula?: unknown };
  if (candidate.kind !== "formula" || typeof candidate.formula !== "string") {
    return operand;
  }
  return {
    ...candidate,
    formula: rewriteFormula(candidate.formula),
  } as T;
}

function rewriteConditionalFormatConditionFormulas(
  condition: ConditionalFormatRule["condition"],
  rewriteFormula: (formula: string) => string,
): ConditionalFormatRule["condition"] {
  const rewritten = { ...condition } as ConditionalFormatRule["condition"];
  switch (rewritten.type) {
    case "cellValue":
      rewritten.value = rewriteFormulaOperand(rewritten.value, rewriteFormula);
      if ("value2" in rewritten) {
        rewritten.value2 = rewriteFormulaOperand(rewritten.value2, rewriteFormula);
      }
      return rewritten;
    case "text":
      rewritten.value = rewriteFormulaOperand(rewritten.value, rewriteFormula);
      return rewritten;
    case "colorScale":
      for (const key of ["min", "mid", "max"] as const) {
        const stop = rewritten[key];
        if (stop?.type === "formula") {
          rewritten[key] = {
            ...stop,
            value: rewriteFormulaOperand(stop.value, rewriteFormula),
          };
        }
      }
      return rewritten;
    case "dataBar":
      for (const key of ["min", "max"] as const) {
        const stop = rewritten[key];
        if (stop?.type === "formula") {
          rewritten[key] = {
            ...stop,
            value: rewriteFormulaOperand(stop.value, rewriteFormula),
          };
        }
      }
      return rewritten;
    case "formula":
      rewritten.formula = rewriteFormula(rewritten.formula);
      return rewritten;
    case "date":
      if ("value" in rewritten) {
        rewritten.value = rewriteFormulaOperand(rewritten.value, rewriteFormula);
      }
      return rewritten;
    case "blank":
    case "error":
    case "duplicateValues":
    case "rankedValues":
    case "averageValues":
      return rewritten;
  }
}

function remapChartCellReference(
  reference: ChartCellReference | undefined,
  sourceSheetId: string,
  copiedSheetId: string,
): ChartCellReference | undefined {
  return reference
    ? {
        ...reference,
        sheetId: reference.sheetId === sourceSheetId
          ? copiedSheetId
          : reference.sheetId,
        cell: { ...reference.cell },
      }
    : undefined;
}

function remapChartRangeReference(
  reference: ChartRangeReference | undefined,
  sourceSheetId: string,
  copiedSheetId: string,
): ChartRangeReference | undefined {
  return reference
    ? {
        ...reference,
        sheetId: reference.sheetId === sourceSheetId
          ? copiedSheetId
          : reference.sheetId,
        range: {
          start: { ...reference.range.start },
          end: { ...reference.range.end },
          ...(reference.range.sheet ? { sheet: reference.range.sheet } : {}),
        },
      }
    : undefined;
}

function remapCopiedChartSpec(
  chart: ChartSheetObjectSpec,
  sourceSheetId: string,
  copiedSheetId: string,
  tableIds: ReadonlyMap<string, string>,
  pivotTableIds: ReadonlyMap<string, string>,
): ChartSheetObjectSpec {
  const remapSource = (source: ChartDataSource | undefined): ChartDataSource | undefined => {
    if (!source) return undefined;
    if (source.kind === "range") {
      return {
        ...source,
        sheetId: source.sheetId === sourceSheetId ? copiedSheetId : source.sheetId,
        range: {
          start: { ...source.range.start },
          end: { ...source.range.end },
          ...(source.range.sheet ? { sheet: source.range.sheet } : {}),
        },
      };
    }
    if (source.kind === "table") {
      return {
        ...source,
        tableId: tableIds.get(source.tableId) ?? source.tableId,
        ...(source.columnIds ? { columnIds: [...source.columnIds] } : {}),
      };
    }
    if (source.kind === "pivotTableResult") {
      return {
        ...source,
        pivotTableId: pivotTableIds.get(source.pivotTableId) ?? source.pivotTableId,
      };
    }
    return { ...source };
  };

  const next = normalizeChartSpec(chart);
  next.source = remapSource(next.source);
  next.categorySource = remapChartRangeReference(
    next.categorySource,
    sourceSheetId,
    copiedSheetId,
  );
  next.series = next.series?.map((series) => ({
    ...series,
    bubbleSizeSource: remapChartRangeReference(
      series.bubbleSizeSource,
      sourceSheetId,
      copiedSheetId,
    ),
    nameSource: remapChartCellReference(
      series.nameSource,
      sourceSheetId,
      copiedSheetId,
    ),
    valuesSource: remapChartRangeReference(
      series.valuesSource,
      sourceSheetId,
      copiedSheetId,
    ),
    xValuesSource: remapChartRangeReference(
      series.xValuesSource,
      sourceSheetId,
      copiedSheetId,
    ),
  }));
  if (next.titleOptions) {
    next.titleOptions = {
      ...next.titleOptions,
      source: remapChartCellReference(
        next.titleOptions.source,
        sourceSheetId,
        copiedSheetId,
      ),
    };
  }
  if (next.axes) {
    for (const axisKey of [
      "primaryCategory",
      "primaryValue",
      "secondaryCategory",
      "secondaryValue",
    ] as const) {
      const axis = next.axes[axisKey];
      if (!axis?.title) continue;
      axis.title = {
        ...axis.title,
        source: remapChartCellReference(
          axis.title.source,
          sourceSheetId,
          copiedSheetId,
        ),
      };
    }
  }
  return next;
}

function nextCopyName(
  sourceName: string,
  usedNames: ReadonlySet<string>,
  separator: " (" | "_",
): string {
  let index = 2;
  while (true) {
    const candidate = separator === " ("
      ? `${sourceName} (${index})`
      : `${sourceName}_${index}`;
    if (!usedNames.has(candidate.toUpperCase())) return candidate;
    index += 1;
  }
}

function nextDefaultSheetName(
  sheets: Readonly<Record<string, Worksheet>>,
  startIndex: number,
  reservedName?: string,
): string {
  const usedNames = new Set(
    Object.values(sheets).map((sheet) => normalizeNamedRangeKey(sheet.name)),
  );
  if (reservedName) usedNames.add(normalizeNamedRangeKey(reservedName));
  let index = Math.max(1, startIndex);
  while (usedNames.has(`SHEET${index}`)) index += 1;
  return `Sheet${index}`;
}

function hasWorksheetQualifierName(
  sheets: Readonly<Record<string, Worksheet>>,
  qualifier: string,
): boolean {
  const qualifierKey = normalizeNamedRangeKey(qualifier);
  return Object.values(sheets).some(
    (sheet) => normalizeNamedRangeKey(sheet.name) === qualifierKey,
  );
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

interface SheetBorderEdgePatch extends BorderEdgePatch {
  sheetId: string;
}

export interface CreateChartSheetObjectOptions {
  anchor: SheetObjectAnchorInput;
  chart?: ChartSheetObjectSpec;
  name?: string;
  title?: string;
}

export interface CreatePivotChartSheetObjectOptions {
  anchor: SheetObjectAnchorInput;
  name?: string;
  pivotTableId: string;
  title?: string;
  type?: ChartType;
}

export interface CreatePivotSlicerSheetObjectOptions {
  anchor: SheetObjectAnchorInput;
  fieldId: string;
  name?: string;
  pivotTableId: string;
  presentation?: "list" | "timeline";
  timelineLevel?: PivotTimelineLevel;
}

export type PivotSlicerMutationResult =
  | {
      ok: true;
      changed: boolean;
      object: SheetObject;
    }
  | {
      ok: false;
      code: "invalidSlicerMutation" | "pivotRefreshFailed";
      error?: PivotRefreshError;
    };

export interface PivotSlicerMutationTask {
  cancel(): void;
  result: Promise<PivotSlicerMutationResult>;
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
  private readonly pivotOrchestrator: PivotTableOrchestrator;
  private readonly numericBackend: NumericBackend;
  private locale: string | undefined;
  private functionLanguage: FormulaLanguageSetting;
  private dateOrderPreference: DateOrderPreference;
  private decimalSeparator: string;
  private thousandsSeparator: string;
  private currencySymbol: string;
  private workbookName: string | undefined;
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
  private dataValidationCounter = 0;
  private sheetObjectCounter = 0;
  private runtimeRevision = 0;
  private defaultGridRows = DEFAULT_ROWS;
  private defaultGridCols = DEFAULT_COLS;
  private readonly pivotComputationExecutor: PivotComputationExecutor;
  private readonly pivotComputationTasks = new Map<
    PivotTableId,
    Set<PivotComputationTaskHandle>
  >();

  /**
   * Creates a new engine with optional persistence and grid sizing settings.
   */
  constructor(options: EngineOptions = {}) {
    this.persistence = options.persistence ?? null;
    this.numericBackend = options.numericBackend ?? numberBackend;
    this.pivotComputationExecutor =
      options.pivotComputationExecutor
      ?? synchronousPivotComputationExecutor;
    this.locale = options.locale;
    this.functionLanguage = normalizeFunctionLanguageSetting(options.functionLanguage);
    this.hasConfiguredLocale = options.locale !== undefined;
    this.hasConfiguredFunctionLanguage = options.functionLanguage !== undefined;
    this.dateOrderPreference = options.dateOrderPreference ?? "browser";
    this.decimalSeparator = normalizeSeparatorSetting(options.decimalSeparator);
    this.thousandsSeparator = normalizeSeparatorSetting(options.thousandsSeparator);
    this.currencySymbol = normalizeCurrencySetting(options.currencySymbol);
    this.workbookName = options.workbookName?.trim() || undefined;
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
    this.defaultGridRows = normalizeGridDimension(options.rows, DEFAULT_ROWS);
    this.defaultGridCols = normalizeGridDimension(options.cols, DEFAULT_COLS);
    const initial = this.initState();
    if (
      this.workbookName
      && hasWorksheetQualifierName(initial.sheets, this.workbookName)
    ) {
      this.workbookName = undefined;
    }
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
      sheets: Object.fromEntries(
        Object.entries(initial.sheets).map(([sheetId, sheet]) => [
          sheetId,
          {
            ...sheet,
            gridRows: normalizeGridDimension(sheet.gridRows, rows),
            gridCols: normalizeGridDimension(sheet.gridCols, cols),
          },
        ]),
      ),
      config: { rows, cols },
    };
    this.pivotOrchestrator = new PivotTableOrchestrator({
      getDocument: () => this.state,
      getDocumentRevision: () => this.runtimeRevision,
      updateDocument: (mutation, mutationOptions) => {
        this.updateDocument(mutation, {
          ...mutationOptions,
          refreshAutomaticPivotSources: false,
        });
      },
      resolveSource: (source) => this.resolvePivotSource(source),
      getFormulaGraph: () => this.formulaRecalcPlan.graph,
      getLocale: () => this.locale,
      nextConditionalFormatRuleId: () => this.nextConditionalFormatRuleId(),
      notifyRuntimeChange: () => this.notify(),
      registerComputationTask: (pivotTableIds, task) => {
        this.registerPivotComputationTask(pivotTableIds, task);
      },
      rebuildFormulaPlan: (document) => this.rebuildFormulaPlan(document),
      numericBackend: this.numericBackend,
    });
    this.syncNextBorderWriteOrder();
    this.syncConditionalFormatCounter();
    this.syncDataValidationCounter();
    this.syncTableCounter();
    this.pivotOrchestrator.syncCounter();
    this.syncSheetObjectCounter();
    this.pivotOrchestrator.rebuildResultStates();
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
   * Returns the monotonic workbook runtime revision used by read-model caches.
   */
  getRuntimeRevision(): number {
    return this.runtimeRevision;
  }

  /**
   * Returns a deep cloned snapshot suitable for history and restoration.
   */
  createDocumentSnapshot(): DocumentSnapshot {
    return cloneDocument(this.state);
  }

  /**
   * Returns a detached cell snapshot for lightweight session history.
   */
  createCellSnapshot(sheetId: string, row: number, col: number): CellData | undefined {
    const cell = this.state.sheets[sheetId]?.cells[cellKey(row, col)];
    return cell ? cloneDocumentCell(cell) : undefined;
  }

  /**
   * Returns a sparse snapshot of one cell range for lightweight bulk history.
   */
  createCellRangeSnapshot(
    sheetId: string,
    range: SelectionRange,
  ): CellRangeSnapshot {
    const sheet = this.state.sheets[sheetId];
    const requestedBounds = normalizeBounds(range);
    let bounds = requestedBounds;
    for (const merge of Object.values(sheet?.merges ?? {})) {
      const mergeBounds = normalizeBounds(merge);
      if (!doBoundsIntersect(requestedBounds, mergeBounds)) continue;
      bounds = {
        topLeft: {
          row: Math.min(bounds.topLeft.row, mergeBounds.topLeft.row),
          col: Math.min(bounds.topLeft.col, mergeBounds.topLeft.col),
        },
        bottomRight: {
          row: Math.max(bounds.bottomRight.row, mergeBounds.bottomRight.row),
          col: Math.max(bounds.bottomRight.col, mergeBounds.bottomRight.col),
        },
      };
    }
    const cells: Record<string, CellData> = {};
    for (const [key, cell] of Object.entries(sheet?.cells ?? {})) {
      const coord = parseCellCoordKey(key);
      if (!coord || !boundsContainCoord(bounds, coord)) continue;
      cells[key] = cloneDocumentCell(cell);
    }
    return {
      cells,
      config: { ...this.state.config },
      range: boundsToRegion(bounds),
      sheetGridSizes: Object.fromEntries(
        Object.entries(this.state.sheets).map(([id, sheet]) => [
          id,
          {
            ...(sheet.gridCols !== undefined ? { gridCols: sheet.gridCols } : {}),
            ...(sheet.gridRows !== undefined ? { gridRows: sheet.gridRows } : {}),
          },
        ]),
      ),
      sheetId,
    };
  }

  /**
   * Cell deltas are safe when the target sheet has no table metadata whose
   * auto-expansion or calculated-column state could be changed by the edit.
   */
  canUseCellSnapshotHistory(sheetId: string): boolean {
    return Boolean(this.state.sheets[sheetId])
      && !Object.values(this.state.tables).some((table) => table.sheetId === sheetId);
  }

  /**
   * Range deltas are safe when cell writes cannot reshape table metadata.
   */
  canUseCellRangeSnapshotHistory(sheetId: string): boolean {
    return this.canUseCellSnapshotHistory(sheetId);
  }

  /**
   * Restores one detached cell snapshot and recalculates only its dependents.
   * Intended for session undo/redo; validation and PivotTable write protection
   * were already enforced by the original command.
   */
  restoreCellSnapshot(
    sheetId: string,
    row: number,
    col: number,
    snapshot: CellData | undefined,
  ): boolean {
    if (!this.state.sheets[sheetId]) return false;
    const key = cellKey(row, col);
    const qualifiedKey = `${sheetId}!${key}`;
    this.updateDocument((document) => {
      const sheet = document.sheets[sheetId];
      if (!sheet) return;
      if (snapshot) {
        sheet.cells[key] = cloneDocumentCell(snapshot);
      } else {
        delete sheet.cells[key];
      }
      this.syncFormulaPlanCell(document, sheetId, key);
    }, {
      dirtyFormulaRoots: [qualifiedKey],
      dirtyPivotSourceCells: [qualifiedKey],
    });
    return true;
  }

  /**
   * Restores a sparse cell-range snapshot and rebuilds formula dependencies
   * once for the range transaction.
   */
  restoreCellRangeSnapshot(snapshot: CellRangeSnapshot): boolean {
    if (!this.state.sheets[snapshot.sheetId]) return false;
    const bounds = normalizeBounds(snapshot.range);
    this.updateDocument((document) => {
      const sheet = document.sheets[snapshot.sheetId];
      if (!sheet) return;
      for (const key of Object.keys(sheet.cells)) {
        const coord = parseCellCoordKey(key);
        if (coord && boundsContainCoord(bounds, coord)) {
          delete sheet.cells[key];
        }
      }
      for (const [key, cell] of Object.entries(snapshot.cells)) {
        sheet.cells[key] = cloneDocumentCell(cell);
      }
      document.config = { ...snapshot.config };
      for (const [id, gridSize] of Object.entries(snapshot.sheetGridSizes)) {
        const target = document.sheets[id];
        if (!target) continue;
        if (gridSize.gridRows === undefined) {
          delete target.gridRows;
        } else {
          target.gridRows = gridSize.gridRows;
        }
        if (gridSize.gridCols === undefined) {
          delete target.gridCols;
        } else {
          target.gridCols = gridSize.gridCols;
        }
      }
    }, {
      dirtyPivotSourceRanges: [{
        sheetId: snapshot.sheetId,
        range: snapshot.range,
      }],
      formulaPlan: "rebuild",
    });
    return true;
  }

  /**
   * Returns a detached, persistence-ready representation of the whole workbook.
   */
  createWorkbookDocument(): WorkbookDocument {
    const snapshot = cloneDocument(this.state);
    return {
      sheets: snapshot.sheets,
      sheetOrder: snapshot.sheetOrder,
      config: { ...snapshot.config },
      namedRanges: snapshot.namedRanges,
      tables: snapshot.tables,
      pivotSources: snapshot.pivotSources ?? {},
      pivotTables: createPersistedSpreadsheetPivotTables(snapshot.pivotTables),
      sheetObjects: snapshot.sheetObjects ?? {},
      locale: this.locale,
      functionLanguage: this.functionLanguage,
      dateOrderPreference: this.dateOrderPreference,
      decimalSeparator: this.decimalSeparator,
      thousandsSeparator: this.thousandsSeparator,
      currencySymbol: this.currencySymbol,
      customColors: [...this.customColors],
    };
  }

  /** @deprecated Use createWorkbookDocument. */
  createPersistedState(): PersistedState {
    return this.createWorkbookDocument();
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
    const pivotSourceDirtiness = this.collectPivotSourceDirtiness(options);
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
    if (
      (options.refreshAutomaticPivotSources ?? true)
      && pivotSourceDirtiness
    ) {
      this.pivotOrchestrator.scheduleAutomaticSourcesRefresh(
        pivotSourceDirtiness,
        this.pivotComputationExecutor,
      );
    }
  }

  private collectPivotSourceDirtiness(
    options: DocumentMutationOptions,
  ): PivotSourceDirtiness | null {
    if (options.invalidateAllPivotSources) return { all: true };

    const cellKeys = new Set(options.dirtyPivotSourceCells ?? []);
    const pending = [...(options.dirtyFormulaRoots ?? [])];
    if (pending.length > 0 && (options.recalc ?? true)) {
      pending.push(...this.formulaRecalcPlan.volatileKeys);
    }
    const visitedFormulaKeys = new Set<string>();
    for (let index = 0; index < pending.length; index += 1) {
      const key = pending[index]!;
      if (visitedFormulaKeys.has(key)) continue;
      visitedFormulaKeys.add(key);
      cellKeys.add(key);
      for (const dependent of this.formulaRecalcPlan.dependents.get(key) ?? []) {
        if (!visitedFormulaKeys.has(dependent)) pending.push(dependent);
      }
    }

    const tableIds = new Set(options.dirtyPivotSourceTableIds ?? []);
    const ranges = options.dirtyPivotSourceRanges?.map((dirtyRange) => ({
      sheetId: dirtyRange.sheetId,
      range: {
        start: { ...dirtyRange.range.start },
        end: { ...dirtyRange.range.end },
      },
    })) ?? [];
    return cellKeys.size > 0 || tableIds.size > 0 || ranges.length > 0
      ? { cellKeys, tableIds, ranges }
      : null;
  }

  /**
   * Replaces the current document with a history snapshot and recalculates formulas.
   */
  replaceDocument(snapshot: DocumentSnapshot): void {
    const restoredDocument = cloneDocument(snapshot);
    normalizeWorkbookSheetMetadata(
      restoredDocument.sheets,
      restoredDocument.sheetOrder,
      restoredDocument.config,
    );
    this.state = {
      ...this.state,
      ...restoredDocument,
    };
    this.syncNextBorderWriteOrder();
    this.syncConditionalFormatCounter();
    this.syncTableCounter();
    this.pivotOrchestrator.syncCounter();
    this.syncSheetObjectCounter();
    this.rebuildFormulaPlan(this.state);
    this.doRecalc();
    this.reapplyFiltersForDocument(this.state);
    this.pivotOrchestrator.rebuildResultStates();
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
      for (const sheet of Object.values(document.sheets)) {
        sheet.gridRows = Math.max(
          normalizeGridDimension(sheet.gridRows, document.config.rows),
          nextRows,
        );
        sheet.gridCols = Math.max(
          normalizeGridDimension(sheet.gridCols, document.config.cols),
          nextCols,
        );
      }
      document.config = {
        rows: Math.max(document.config.rows, nextRows),
        cols: Math.max(document.config.cols, nextCols),
      };
    }, { recalc: false, reapplyFilters: false });

    return true;
  }

  /**
   * Returns the visible grid dimensions for one worksheet.
   */
  getSheetGridSize(sheetId: string): { rows: number; cols: number } {
    const sheet = this.state.sheets[sheetId];
    return {
      rows: normalizeGridDimension(sheet?.gridRows, this.state.config.rows),
      cols: normalizeGridDimension(sheet?.gridCols, this.state.config.cols),
    };
  }

  /**
   * Expands one worksheet while keeping other worksheet ranges unchanged.
   */
  ensureSheetGridSize(sheetId: string, rows: number, cols: number): boolean {
    const sheet = this.state.sheets[sheetId];
    if (!sheet) return false;

    const current = this.getSheetGridSize(sheetId);
    const nextRows = normalizeGridDimension(rows, current.rows);
    const nextCols = normalizeGridDimension(cols, current.cols);
    if (nextRows <= current.rows && nextCols <= current.cols) return false;

    this.updateDocument((document) => {
      this.expandSheetGridSizeInDocument(document, sheetId, nextRows, nextCols);
    }, { recalc: false, reapplyFilters: false });

    return true;
  }

  private expandSheetGridSizeInDocument(
    document: SpreadsheetDocumentState,
    sheetId: string,
    rows: number,
    cols: number,
  ): boolean {
    const target = document.sheets[sheetId];
    if (!target) return false;
    const previousRows = document.config.rows;
    const previousCols = document.config.cols;
    const currentRows = normalizeGridDimension(target.gridRows, previousRows);
    const currentCols = normalizeGridDimension(target.gridCols, previousCols);
    const nextRows = normalizeGridDimension(rows, currentRows);
    const nextCols = normalizeGridDimension(cols, currentCols);
    if (nextRows <= currentRows && nextCols <= currentCols) return false;

    for (const candidate of Object.values(document.sheets)) {
      candidate.gridRows = normalizeGridDimension(candidate.gridRows, previousRows);
      candidate.gridCols = normalizeGridDimension(candidate.gridCols, previousCols);
    }
    target.gridRows = Math.max(target.gridRows ?? previousRows, nextRows);
    target.gridCols = Math.max(target.gridCols ?? previousCols, nextCols);
    document.config = {
      rows: Math.max(previousRows, target.gridRows),
      cols: Math.max(previousCols, target.gridCols),
    };
    return true;
  }

  getDataValidationRules(sheetId: string): DataValidationRule[] {
    const rules = this.state.sheets[sheetId]?.dataValidationRules;
    return (normalizeDataValidationRules(rules) ?? []).map((rule) => (
      this.getDataValidationRuleReadModel(rule)
    ));
  }

  getDataValidationRule(
    sheetId: string,
    coord: CellCoord,
  ): DataValidationRule | null {
    const rule = getDataValidationRuleForCoord(
      this.state.sheets[sheetId]?.dataValidationRules,
      coord,
    );
    if (!rule) return null;
    const normalized = normalizeDataValidationRule(rule, rule.id);
    return normalized ? this.getDataValidationRuleReadModel(normalized) : null;
  }

  private getDataValidationRuleReadModel(
    rule: DataValidationRule,
  ): DataValidationRule {
    if (rule.condition.kind !== "list") return rule;
    if (rule.condition.source.kind !== "literal") return rule;
    // Keep the pre-M3.2 literal condition shape enumerable for consumers that
    // compare legacy read models, while exposing source for new callers.
    Object.defineProperty(rule.condition, "source", {
      configurable: true,
      enumerable: false,
      value: rule.condition.source,
      writable: true,
    });
    return rule;
  }

  getDataValidationResult(
    sheetId: string,
    coord: CellCoord,
    input: string,
    candidate?: CellData,
    validationDocument?: SpreadsheetDocumentState,
    validationNow = new Date(),
  ): DataValidationCheckResult {
    const target = this.resolveSheetCoord(this.state.sheets[sheetId], coord);
    const rule = getDataValidationRuleForCoord(
      this.state.sheets[sheetId]?.dataValidationRules,
      target,
    );
    const settings = this.getSettings();
    const usesFormulaValidation = rule?.condition.kind === "number"
      || rule?.condition.kind === "customFormula";
    let validationCandidate = usesFormulaValidation
      ? candidate ?? this.parseCellInput(input)
      : undefined;
    let operandDocument = validationDocument;
    if (
      usesFormulaValidation
      && !validationDocument
      && (
        rule?.condition.kind === "customFormula"
        || validationCandidate?.source?.kind === "formula"
        || (
          rule?.condition.kind === "number"
          && this.hasDataValidationFormulaOperand(rule.condition)
        )
      )
    ) {
      operandDocument = this.createDataValidationPreviewDocument(
        sheetId,
        target,
        validationCandidate!,
        validationNow,
      );
      validationCandidate = operandDocument.sheets[sheetId]?.cells[cellKey(target.row, target.col)]
        ?? validationCandidate;
    }
    const validationRule = operandDocument
      ? getDataValidationRuleForCoord(
          operandDocument.sheets[sheetId]?.dataValidationRules,
          target,
        ) ?? rule
      : rule;
    const formulaAnchor = validationRule?.condition.kind === "number"
      ? validationRule.condition.formulaAnchor ?? normalizeBounds(validationRule.ranges[0]!).topLeft
      : validationRule?.condition.kind === "customFormula"
        ? validationRule.condition.formulaAnchor
        : target;
    const customValidationFormula = validationRule?.condition.kind === "customFormula"
      ? validationRule.condition.formula
      : null;
    return validateDataValidationInput(
      validationRule,
      input,
      validationRule?.condition.kind === "list"
        ? this.resolveDataValidationSource(validationRule.condition.source, sheetId)
        : undefined,
      {
        candidate: validationCandidate,
        ...(validationRule?.condition.kind === "number" && operandDocument
          ? {
              resolveNumericOperand: (operand: DataValidationOperand) => (
                operand.kind === "literal"
                  ? operand.value
                  : evaluateDataValidationNumericOperand(operand, {
                      document: operandDocument,
                      sheetId,
                      coord: target,
                      anchor: formulaAnchor,
                      numeric: this.numericBackend,
                      locale: settings.locale,
                      dateOrderPreference: settings.dateOrderPreference,
                      decimalSeparator: settings.decimalSeparator,
                      thousandsSeparator: settings.thousandsSeparator,
                      functionRegistry: this.formulaFunctionRegistry,
                      now: validationNow,
                      workbookName: this.workbookName,
                    })
              ),
            }
          : {}),
        ...(customValidationFormula && operandDocument
          ? {
              resolveCustomFormula: () => evaluateDataValidationCustomFormula(
                customValidationFormula,
                {
                  document: operandDocument,
                  sheetId,
                  coord: target,
                  anchor: formulaAnchor,
                  numeric: this.numericBackend,
                  locale: settings.locale,
                  dateOrderPreference: settings.dateOrderPreference,
                  decimalSeparator: settings.decimalSeparator,
                  thousandsSeparator: settings.thousandsSeparator,
                  functionRegistry: this.formulaFunctionRegistry,
                  now: validationNow,
                  workbookName: this.workbookName,
                },
              ),
            }
          : {}),
        locale: settings.locale,
        decimalSeparator: settings.decimalSeparator,
        thousandsSeparator: settings.thousandsSeparator,
      },
    );
  }

  resolveDataValidationSource(
    source: DataValidationListSource,
    worksheetId?: string | null,
  ): DataValidationSourceResolution {
    const settings = this.getSettings();
    return resolveDataValidationSource(source, {
      hasSheet: (sourceSheetId) => Boolean(this.state.sheets[sourceSheetId]),
      getCellData: (sourceSheetId, row, col) => (
        this.getCellData(sourceSheetId, row, col)
      ),
      getNamedRange: (name) => this.getNamedRange(name, worksheetId),
      locale: settings.locale,
      dateOrderPreference: settings.dateOrderPreference,
      decimalSeparator: settings.decimalSeparator,
      thousandsSeparator: settings.thousandsSeparator,
      functionLanguage: settings.functionLanguage,
    });
  }

  addListDataValidationRule(
    sheetId: string,
    input: DataValidationListRuleInput,
  ): string | null {
    if (!this.state.sheets[sheetId]) return null;
    const source = input.source ?? {
      kind: "literal" as const,
      values: [...(input.values ?? [])],
    };
    const rule = normalizeDataValidationRule({
      ranges: input.ranges,
      condition: { kind: "list", source },
      invalidBehavior: input.invalidBehavior,
      allowBlank: input.allowBlank,
      inputMessage: input.inputMessage,
      errorMessage: input.errorMessage,
    } satisfies DataValidationRuleInput, this.nextDataValidationId());
    if (!rule) return null;

    this.updateDocument((document) => {
      const sheet = document.sheets[sheetId];
      if (!sheet) return;
      const existing = sheet.dataValidationRules ?? [];
      sheet.dataValidationRules = [
        ...existing.flatMap((candidate) => {
          const remaining = subtractDataValidationRuleRanges(candidate, rule.ranges);
          return remaining ? [remaining] : [];
        }),
        rule,
      ];
    }, { recalc: false, reapplyFilters: false });
    return rule.id;
  }

  addBooleanDataValidationRule(
    sheetId: string,
    input: DataValidationBooleanRuleInput,
  ): string | null {
    if (!this.state.sheets[sheetId]) return null;
    const rule = normalizeDataValidationRule({
      ranges: input.ranges,
      condition: { kind: "boolean" },
      presentation: input.presentation ?? { kind: "checkbox" },
      invalidBehavior: input.invalidBehavior,
      allowBlank: input.allowBlank,
      inputMessage: input.inputMessage,
      errorMessage: input.errorMessage,
    }, this.nextDataValidationId());
    if (!rule) return null;

    this.updateDocument((document) => {
      const sheet = document.sheets[sheetId];
      if (!sheet) return;
      const existing = sheet.dataValidationRules ?? [];
      sheet.dataValidationRules = [
        ...existing.flatMap((candidate) => {
          const remaining = subtractDataValidationRuleRanges(candidate, rule.ranges);
          return remaining ? [remaining] : [];
        }),
        rule,
      ];
    }, { recalc: false, reapplyFilters: false });
    return rule.id;
  }

  addNumericDataValidationRule(
    sheetId: string,
    input: DataValidationNumericRuleInput,
  ): string | null {
    if (!this.state.sheets[sheetId]) return null;
    const operand = this.parseDataValidationNumericOperand(input.operand, input.mode);
    const needsSecondOperand = input.operator === "between" || input.operator === "notBetween";
    const operand2 = needsSecondOperand
      ? this.parseDataValidationNumericOperand(input.operand2, input.mode)
      : null;
    if (operand === null || (needsSecondOperand && operand2 === null)) return null;

    const rule = normalizeDataValidationRule({
      ranges: input.ranges,
      condition: {
        kind: "number",
        mode: input.mode,
        operator: input.operator,
        operand,
        ...(needsSecondOperand ? { operand2: operand2! } : {}),
        ...(input.formulaAnchor ? { formulaAnchor: input.formulaAnchor } : {}),
      },
      invalidBehavior: input.invalidBehavior,
      allowBlank: input.allowBlank,
      inputMessage: input.inputMessage,
      errorMessage: input.errorMessage,
    }, this.nextDataValidationId());
    if (!rule) return null;

    this.updateDocument((document) => {
      const sheet = document.sheets[sheetId];
      if (!sheet) return;
      const existing = sheet.dataValidationRules ?? [];
      sheet.dataValidationRules = [
        ...existing.flatMap((candidate) => {
          const remaining = subtractDataValidationRuleRanges(candidate, rule.ranges);
          return remaining ? [remaining] : [];
        }),
        rule,
      ];
    }, { recalc: false, reapplyFilters: false });
    return rule.id;
  }

  addCustomFormulaDataValidationRule(
    sheetId: string,
    input: DataValidationCustomFormulaRuleInput,
  ): string | null {
    if (!this.state.sheets[sheetId]) return null;
    const parsedFormula = this.parseDataValidationFormulaOperand(
      input.formula,
      input.formulaAnchor ? "canonical" : "user",
    );
    if (!parsedFormula || parsedFormula.kind !== "formula") return null;
    const rule = normalizeDataValidationRule({
      ranges: input.ranges,
      condition: {
        kind: "customFormula",
        formula: parsedFormula.formula,
        ...(input.formulaAnchor ? { formulaAnchor: input.formulaAnchor } : {}),
      },
      invalidBehavior: input.invalidBehavior,
      allowBlank: input.allowBlank,
      inputMessage: input.inputMessage,
      errorMessage: input.errorMessage,
    }, this.nextDataValidationId());
    if (!rule) return null;

    this.updateDocument((document) => {
      const sheet = document.sheets[sheetId];
      if (!sheet) return;
      const existing = sheet.dataValidationRules ?? [];
      sheet.dataValidationRules = [
        ...existing.flatMap((candidate) => {
          const remaining = subtractDataValidationRuleRanges(candidate, rule.ranges);
          return remaining ? [remaining] : [];
        }),
        rule,
      ];
    }, { recalc: false, reapplyFilters: false });
    return rule.id;
  }

  parseDataValidationNumericOperand(
    input: DataValidationOperand | number | string | undefined,
    mode: DataValidationNumericMode = "decimal",
  ): DataValidationOperand | null {
    if (typeof input === "object" && input !== null) {
      if (input.kind === "literal") {
        return isValidDataValidationLiteralOperandValue(input.value, mode)
          ? { kind: "literal", value: input.value }
          : null;
      }
      if (input.kind === "formula") {
        return this.parseDataValidationFormulaOperand(input.formula, "canonical");
      }
      return null;
    }
    if (typeof input === "number") {
      return isValidDataValidationLiteralOperandValue(input, mode)
        ? { kind: "literal", value: input }
        : null;
    }
    if (typeof input !== "string") return null;
    if (isFormulaInput(input)) return this.parseDataValidationFormulaOperand(input);
    if (mode === "textLength") {
      const trimmed = input.trim();
      if (!/^[+-]?\d+$/.test(trimmed)) return null;
      const value = Number(trimmed);
      return isValidDataValidationLiteralOperandValue(value, mode)
        ? { kind: "literal", value }
        : null;
    }
    if (mode === "date" || mode === "time") {
      const temporal = parseTemporalInput(input, this.locale, this.dateOrderPreference);
      if (
        temporal?.kind === mode
        && isValidDataValidationLiteralOperandValue(temporal.serialNumber, mode)
      ) {
        return { kind: "literal", value: temporal.serialNumber };
      }
    }
    const parsed = parseNumericInputWithSeparators(input, {
      locale: this.locale,
      decimalSeparator: this.decimalSeparator,
      thousandsSeparator: this.thousandsSeparator,
    });
    if (parsed === null) return null;
    const value = numericToApproxNumber(parsed);
    return isValidDataValidationLiteralOperandValue(value, mode)
      ? { kind: "literal", value }
      : null;
  }

  private parseDataValidationFormulaOperand(
    input: string,
    formulaMode: "user" | "canonical" = "user",
  ): DataValidationOperand | null {
    const canonical = this.parseCellInput(input, { formulaMode }).input;
    const formula = normalizeDataValidationFormulaOperandInput(
      canonical,
      this.formulaFunctionRegistry,
    );
    return formula ? { kind: "formula", formula } : null;
  }

  clearDataValidationRules(
    sheetId: string,
    ranges: readonly SelectionRange[],
  ): boolean {
    const sheet = this.state.sheets[sheetId];
    if (!sheet?.dataValidationRules || ranges.length === 0) return false;
    const next = sheet.dataValidationRules.flatMap((rule) => {
      const remaining = subtractDataValidationRuleRanges(rule, ranges);
      return remaining ? [remaining] : [];
    });
    const changed = next.length !== sheet.dataValidationRules.length
      || next.some((rule, index) => (
        JSON.stringify(rule) !== JSON.stringify(sheet.dataValidationRules?.[index])
      ));
    if (!changed) return false;

    this.updateDocument((document) => {
      const target = document.sheets[sheetId];
      if (!target) return;
      target.dataValidationRules = next.length > 0 ? next : undefined;
    }, { recalc: false, reapplyFilters: false });
    return true;
  }

  /**
   * Replaces validation across a destination footprint and installs the
   * complete normalized rule plan through one document mutation. This is the
   * bulk counterpart to clear + repeated add calls used by copy/fill flows.
   */
  replaceDataValidationRules(
    sheetId: string,
    targetRanges: readonly SelectionRange[],
    rules: readonly DataValidationRule[],
  ): boolean {
    const sheet = this.state.sheets[sheetId];
    if (!sheet || targetRanges.length === 0) return false;

    const normalizedRules = rules.flatMap((rule) => {
      const normalized = normalizeDataValidationRule(
        { ...rule, id: "" },
        this.nextDataValidationId(),
      );
      return normalized ? [normalized] : [];
    });
    let next = (sheet.dataValidationRules ?? []).flatMap((rule) => {
      const remaining = subtractDataValidationRuleRanges(rule, targetRanges);
      return remaining ? [remaining] : [];
    });
    for (const rule of normalizedRules) {
      next = [
        ...next.flatMap((candidate) => {
          const remaining = subtractDataValidationRuleRanges(candidate, rule.ranges);
          return remaining ? [remaining] : [];
        }),
        rule,
      ];
    }

    const current = sheet.dataValidationRules ?? [];
    const changed = JSON.stringify(next) !== JSON.stringify(current);
    if (!changed) return false;

    this.updateDocument((document) => {
      const target = document.sheets[sheetId];
      if (!target) return;
      target.dataValidationRules = next.length > 0 ? next : undefined;
    }, { recalc: false, reapplyFilters: false });
    return true;
  }

  rewriteDataValidationFormulaReferencesForMove(input: {
    sourceSheetName: string;
    targetSheetName: string;
    sourceStart: CellCoord;
    sourceEnd: CellCoord;
    targetStart: CellCoord;
    skipSheetId?: string;
    skipRanges?: readonly SelectionRange[];
  }): boolean {
    let changed = false;
    this.updateDocument((document) => {
      for (const [sheetId, sheet] of Object.entries(document.sheets)) {
        const skipBounds = sheetId === input.skipSheetId
          ? (input.skipRanges ?? []).map(normalizeBounds)
          : [];
        for (const rule of sheet.dataValidationRules ?? []) {
          if (
            rule.condition.kind !== "number"
            && rule.condition.kind !== "customFormula"
          ) continue;
          if (skipBounds.length > 0 && rule.ranges.some((range) => {
            const bounds = normalizeBounds(range);
            return skipBounds.some((skip) => doBoundsIntersect(bounds, skip));
          })) {
            continue;
          }

          const rewriteOperand = (operand: DataValidationOperand): DataValidationOperand => {
            if (operand.kind === "literal") return operand;
            const formula = rewriteFormulaReferencesForMove(operand.formula, {
              sourceSheetName: input.sourceSheetName,
              targetSheetName: input.targetSheetName,
              referenceHostSheetName: sheet.name,
              outputHostSheetName: sheet.name,
              sourceStart: input.sourceStart,
              sourceEnd: input.sourceEnd,
              targetStart: input.targetStart,
            });
            return formula === operand.formula
              ? operand
              : { kind: "formula", formula };
          };
          if (rule.condition.kind === "customFormula") {
            const formula = rewriteFormulaReferencesForMove(rule.condition.formula, {
              sourceSheetName: input.sourceSheetName,
              targetSheetName: input.targetSheetName,
              referenceHostSheetName: sheet.name,
              outputHostSheetName: sheet.name,
              sourceStart: input.sourceStart,
              sourceEnd: input.sourceEnd,
              targetStart: input.targetStart,
            });
            if (formula === rule.condition.formula) continue;
            rule.condition = { ...rule.condition, formula };
            changed = true;
            continue;
          }

          const operand = rewriteOperand(rule.condition.operand);
          const operand2 = rule.condition.operand2
            ? rewriteOperand(rule.condition.operand2)
            : undefined;
          if (operand === rule.condition.operand && operand2 === rule.condition.operand2) continue;
          rule.condition = {
            ...rule.condition,
            operand,
            ...(operand2 ? { operand2 } : {}),
          };
          changed = true;
        }
      }
    }, { recalc: false, reapplyFilters: false });
    return changed;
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
    const validation = this.getDataValidationResult(sheetId, target, input);
    if (!validation.valid && validation.behavior === "reject") {
      return {
        ok: false,
        error: this.createDataValidationError(sheetId, target, validation),
      };
    }

    const warning = !validation.valid && validation.behavior === "warn"
      ? this.createDataValidationWarning(sheetId, target, validation)
      : undefined;
    const dirtyFormulaRoots: string[] = [];
    this.updateDocument((document) => {
      const sheet = document.sheets[sheetId];
      if (!sheet) return;

      const target = this.resolveSheetCoord(sheet, { row, col });
      const key = cellKey(target.row, target.col);
      dirtyFormulaRoots.push(`${sheetId}!${key}`);
      if (input === "") {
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
    return warning ? { ok: true, warning } : { ok: true };
  }

  /** Sets durable hyperlink metadata without changing the cell's visible input. */
  setCellHyperlink(
    sheetId: string,
    row: number,
    col: number,
    hyperlink: CellHyperlink,
  ): boolean {
    const hostSheet = this.state.sheets[sheetId];
    if (
      !hostSheet
      || !Number.isInteger(row)
      || !Number.isInteger(col)
      || row < 0
      || col < 0
      || row >= this.state.config.rows
      || col >= this.state.config.cols
    ) return false;
    if (this.rejectProtectedPivotCellWrites([{ sheetId, row, col }])) return false;

    let normalized: CellHyperlink;
    if (hyperlink.kind === "external") {
      const target = hyperlink.target.trim();
      if (!target) return false;
      normalized = {
        ...hyperlink,
        target,
        ...(hyperlink.location?.trim() ? { location: hyperlink.location.trim() } : {}),
      };
    } else if (hyperlink.kind === "range") {
      if (!this.state.sheets[hyperlink.sheetId]) return false;
      const bounds = normalizeBounds(hyperlink.range);
      if (
        bounds.topLeft.row < 0
        || bounds.topLeft.col < 0
        || bounds.bottomRight.row >= this.state.config.rows
        || bounds.bottomRight.col >= this.state.config.cols
      ) return false;
      normalized = {
        ...hyperlink,
        range: {
          start: { ...bounds.topLeft },
          end: { ...bounds.bottomRight },
        },
      };
    } else {
      const namedRange = this.getNamedRange(hyperlink.name, sheetId);
      if (!namedRange || namedRange.refersTo || namedRange.referenceError) return false;
      normalized = { ...hyperlink, name: namedRange.name };
    }

    const key = cellKey(row, col);
    const current = hostSheet.cells[key]?.hyperlink;
    if (JSON.stringify(current) === JSON.stringify(normalized)) return false;
    this.updateDocument((document) => {
      const sheet = document.sheets[sheetId];
      if (!sheet) return;
      const cell = sheet.cells[key]
        ? { ...sheet.cells[key]! }
        : { input: "", value: null } satisfies CellData;
      cell.hyperlink = cloneCellHyperlink(normalized);
      sheet.cells[key] = cell;
    }, { recalc: false, reapplyFilters: false });
    return true;
  }

  /** Removes durable hyperlink metadata without clearing the cell's visible value. */
  removeCellHyperlink(sheetId: string, row: number, col: number): boolean {
    const sheet = this.state.sheets[sheetId];
    const key = cellKey(row, col);
    if (!sheet?.cells[key]?.hyperlink) return false;
    if (this.rejectProtectedPivotCellWrites([{ sheetId, row, col }])) return false;

    this.updateDocument((document) => {
      const targetSheet = document.sheets[sheetId];
      const current = targetSheet?.cells[key];
      if (!targetSheet || !current) return;
      const next = { ...current };
      delete next.hyperlink;
      if (
        next.input === ""
        && next.value === null
        && !next.source
        && !next.format
        && !next.spill
        && !next.note
        && !next.commentThread
      ) {
        delete targetSheet.cells[key];
      } else {
        targetSheet.cells[key] = next;
      }
    }, { recalc: false, reapplyFilters: false });
    return true;
  }

  /**
   * Builds parsed cell data using this workbook instance's runtime settings.
   */
  private parseCellInput(input: string, options: ParseCellInputOptions = {}): CellData {
    return createCellDataFromInput(input, {
      numericBackend: this.numericBackend,
      locale: this.locale,
      dateOrderPreference: this.dateOrderPreference,
      decimalSeparator: this.decimalSeparator,
      thousandsSeparator: this.thousandsSeparator,
      functionLanguage: this.functionLanguage,
      formulaMode: options.formulaMode,
      functionRegistry: this.formulaFunctionRegistry,
      format: options.format,
    });
  }

  private hasDataValidationFormulaOperand(
    condition: Extract<DataValidationRule["condition"], { kind: "number" }>,
  ): boolean {
    return condition.operand.kind === "formula"
      || condition.operand2?.kind === "formula";
  }

  private createDataValidationPreviewDocument(
    sheetId: string,
    coord: CellCoord,
    candidate: CellData,
    validationNow: Date,
  ): SpreadsheetDocumentState {
    const previewSnapshot = cloneDocument(this.state);
    const preview: SpreadsheetDocumentState = {
      ...previewSnapshot,
      pivotSources: previewSnapshot.pivotSources ?? {},
      pivotTables: previewSnapshot.pivotTables ?? {},
      sheetObjects: previewSnapshot.sheetObjects ?? {},
    };
    const sheet = preview.sheets[sheetId];
    if (!sheet) return preview;
    const key = cellKey(coord.row, coord.col);
    if (candidate.input === "") {
      delete sheet.cells[key];
    } else {
      sheet.cells[key] = candidate;
    }
    if (Object.values(preview.tables).some((table) => table.sheetId === sheetId)) {
      this.syncTableCellWriteMutations(
        preview,
        [{ sheetId, coord }],
        candidate.input === "" ? [] : [{ sheetId, coord }],
        false,
      );
    }
    recalculate(preview.sheets, preview.sheetOrder, this.numericBackend, {
      locale: this.locale,
      functionLanguage: this.functionLanguage,
      dateOrderPreference: this.dateOrderPreference,
      decimalSeparator: this.decimalSeparator,
      thousandsSeparator: this.thousandsSeparator,
      namedRanges: preview.namedRanges,
      tables: preview.tables,
      functionRegistry: this.formulaFunctionRegistry,
      now: validationNow,
      workbookName: this.workbookName,
    });
    return preview;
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

  private createDataValidationWriteCandidates(
    entries: readonly CellWrite[],
    validationNow: Date,
  ): {
    candidates: Map<string, CellData>;
    document?: SpreadsheetDocumentState;
  } | null {
    const formulaValidationTargetKeys = new Set<string>();
    const formulaValidationTargetRules = new Map<
      string,
      Extract<DataValidationRule["condition"], { kind: "number" | "customFormula" }>
    >();
    for (const write of entries) {
      if (write.kind === "format") continue;
      const target = this.resolveSheetCoord(this.state.sheets[write.sheetId], write);
      const rule = getDataValidationRuleForCoord(
        this.state.sheets[write.sheetId]?.dataValidationRules,
        target,
      );
      if (
        rule?.condition.kind === "number"
        || rule?.condition.kind === "customFormula"
      ) {
        const key = `${write.sheetId}!${cellKey(write.row, write.col)}`;
        formulaValidationTargetKeys.add(key);
        formulaValidationTargetRules.set(key, rule.condition);
      }
    }
    if (formulaValidationTargetKeys.size === 0) return null;

    const candidates = new Map<string, CellData>();
    for (const write of entries) {
      if (write.kind === "format") continue;
      const candidateKey = `${write.sheetId}!${cellKey(write.row, write.col)}`;
      if (!formulaValidationTargetKeys.has(candidateKey)) continue;
      candidates.set(candidateKey, this.createDataValidationWriteCandidate(write));
    }

    const needsFormulaPreview = [...formulaValidationTargetKeys].some((key) => {
      const condition = formulaValidationTargetRules.get(key)!;
      return condition.kind === "customFormula"
        || candidates.get(key)?.source?.kind === "formula"
        || this.hasDataValidationFormulaOperand(condition);
    });
    if (!needsFormulaPreview) return { candidates };

    for (const write of entries) {
      if (write.kind === "format") continue;
      const candidateKey = `${write.sheetId}!${cellKey(write.row, write.col)}`;
      if (formulaValidationTargetKeys.has(candidateKey)) continue;
      candidates.set(candidateKey, this.createDataValidationWriteCandidate(write));
    }

    const previewSnapshot = cloneDocument(this.state);
    const preview: SpreadsheetDocumentState = {
      ...previewSnapshot,
      pivotSources: previewSnapshot.pivotSources ?? {},
      pivotTables: previewSnapshot.pivotTables ?? {},
      sheetObjects: previewSnapshot.sheetObjects ?? {},
    };
    const headerSyncTargets: Array<{ sheetId: string; coord: CellCoord }> = [];
    const autoExpansionTargets: TableAutoExpansionCellEdit[] = [];
    for (const write of entries) {
      if (write.kind === "format") continue;
      const key = cellKey(write.row, write.col);
      const sheet = preview.sheets[write.sheetId];
      if (!sheet) continue;
      switch (write.kind) {
        case "clear-input": {
          const format = cloneCellFormat(sheet.cells[key]?.format);
          if (format) {
            sheet.cells[key] = { input: "", value: null, format };
          } else {
            delete sheet.cells[key];
          }
          headerSyncTargets.push({ sheetId: write.sheetId, coord: write });
          break;
        }
        case "delete":
          delete sheet.cells[key];
          headerSyncTargets.push({ sheetId: write.sheetId, coord: write });
          break;
        case "input":
        case "literal-value":
        case "value-input":
          sheet.cells[key] = candidates.get(`${write.sheetId}!${key}`)!;
          headerSyncTargets.push({ sheetId: write.sheetId, coord: write });
          autoExpansionTargets.push({ sheetId: write.sheetId, coord: write });
          break;
      }
    }
    this.syncTableCellWriteMutations(
      preview,
      headerSyncTargets,
      autoExpansionTargets,
      false,
    );
    recalculate(preview.sheets, preview.sheetOrder, this.numericBackend, {
      locale: this.locale,
      functionLanguage: this.functionLanguage,
      dateOrderPreference: this.dateOrderPreference,
      decimalSeparator: this.decimalSeparator,
      thousandsSeparator: this.thousandsSeparator,
      namedRanges: preview.namedRanges,
      tables: preview.tables,
      functionRegistry: this.formulaFunctionRegistry,
      now: validationNow,
      workbookName: this.workbookName,
    });
    for (const write of entries) {
      if (write.kind === "format") continue;
      const key = cellKey(write.row, write.col);
      candidates.set(`${write.sheetId}!${key}`, preview.sheets[write.sheetId]?.cells[key] ?? {
        input: "",
        value: null,
      });
    }
    return { candidates, document: preview };
  }

  private createDataValidationWriteCandidate(
    write: Exclude<CellWrite, { kind: "format" }>,
  ): CellData {
    switch (write.kind) {
      case "input":
        return this.parseCellInput(write.input, {
          format: write.format,
          formulaMode: write.formulaMode,
        });
      case "literal-value": {
        const format = cloneCellFormat(write.format);
        const input = write.source?.kind === "text"
          && isFormulaInput(write.input)
          ? `'${write.input}`
          : write.input;
        return {
          input,
          value: clonePivotCellValue(write.value),
          ...(write.source ? { source: { ...write.source } } : {}),
          ...(format ? { format } : {}),
        };
      }
      case "value-input":
        return this.parseCellInput(
          this.resolveValuePasteInput(write.displayText, write.fallback),
          { format: write.format },
        );
      case "clear-input":
      case "delete":
        return { input: "", value: null };
    }
  }

  /**
   * Fills a selected range from its direction-specific source edge. Copy fills
   * translate relative formula references for every destination; series fills
   * derive typed values from each source-edge lane. The batch is recalculated,
   * table-synchronized, validated, notified, and persisted as one workbook
   * mutation.
   */
  fillRange(
    sheetId: string,
    range: SelectionRange,
    options: WorkbookFillOptions,
  ): WorkbookFillResult {
    const sheet = this.state.sheets[sheetId];
    if (!sheet) return { ok: true, changed: false, changedCount: 0 };
    if (this.hasMergeInRange(sheetId, normalizeBounds(range))) {
      return { ok: true, changed: false, changedCount: 0 };
    }
    const fillPlan = createWorkbookFillPlan({
      dateOrderPreference: this.dateOrderPreference,
      locale: this.locale,
      numericBackend: this.numericBackend,
      options,
      range,
      sheet,
      sheetId,
    });
    const protectedRegionRejection = this.rejectProtectedPivotCellWrites(
      fillPlan.targetCoords.map((coord) => ({ sheetId, ...coord })),
    );
    if (protectedRegionRejection) {
      return { ...protectedRegionRejection, changed: false, changedCount: 0 };
    }
    const { writes } = fillPlan;
    const validationPlan = createWorkbookFillValidationPlan(
      sheet,
      range,
      options.direction,
      fillPlan.targetCoords,
    );
    const previousValidationRules = sheet.dataValidationRules;
    let nextValidationRules = (previousValidationRules ?? []).flatMap((rule) => {
      const remaining = subtractDataValidationRuleRanges(rule, validationPlan.targetRanges);
      return remaining ? [remaining] : [];
    });
    for (const rule of validationPlan.rules) {
      const normalized = normalizeDataValidationRule(
        { ...rule, id: "" },
        this.nextDataValidationId(),
      );
      if (!normalized) continue;
      nextValidationRules = [
        ...nextValidationRules.flatMap((candidate) => {
          const remaining = subtractDataValidationRuleRanges(candidate, normalized.ranges);
          return remaining ? [remaining] : [];
        }),
        normalized,
      ];
    }
    const validationSemantics = (rules: readonly DataValidationRule[]) => rules.map((rule) => {
      const { id: _id, ...semantics } = rule;
      return semantics;
    });
    const validationChanged = JSON.stringify(validationSemantics(nextValidationRules))
      !== JSON.stringify(validationSemantics(previousValidationRules ?? []));
    if (writes.length === 0 && fillPlan.borderPatches.length === 0 && !validationChanged) {
      return { ok: true, changed: false, changedCount: 0 };
    }

    if (validationChanged) {
      sheet.dataValidationRules = nextValidationRules.length > 0
        ? nextValidationRules
        : undefined;
    }

    const result = writes.length > 0 || fillPlan.borderPatches.length > 0
      ? this.writeCellsWithBorderEdges(
          writes,
          { recalc: writes.length > 0 },
          fillPlan.borderPatches.map((patch) => ({ ...patch, sheetId })),
        )
      : (() => {
          this.updateDocument(() => {}, { recalc: false, reapplyFilters: false });
          return { ok: true } as const;
        })();
    if (!result.ok && validationChanged) {
      sheet.dataValidationRules = previousValidationRules;
    }
    return {
      ...result,
      changed: result.ok,
      changedCount: result.ok
        ? writes.length + fillPlan.borderPatches.length + (validationChanged ? 1 : 0)
        : 0,
    };
  }

  /**
   * Applies a batch of cell-level writes and recalculates once for the batch.
   */
  writeCells(
    writes: Iterable<CellWrite>,
    options: WriteCellsOptions = {},
  ): CellWriteResult {
    return this.writeCellsWithBorderEdges(writes, options, []);
  }

  private writeCellsWithBorderEdges(
    writes: Iterable<CellWrite>,
    options: WriteCellsOptions,
    borderEdgePatches: readonly SheetBorderEdgePatch[],
  ): CellWriteResult {
    const entries = [...writes];
    if (entries.length === 0 && borderEdgePatches.length === 0) return { ok: true };
    const rejection = this.rejectProtectedPivotCellWrites([
      ...entries,
      ...this.getBorderEdgePatchTargets(borderEdgePatches),
    ]);
    if (rejection) return rejection;
    const warnings: DataValidationWarning[] = [];
    const hasRelevantDataValidation = entries.some((write) => (
      (this.state.sheets[write.sheetId]?.dataValidationRules?.length ?? 0) > 0
    ));
    if (hasRelevantDataValidation) {
      const validationNow = new Date();
      const validationPreview = this.createDataValidationWriteCandidates(
        entries,
        validationNow,
      );
      for (const write of entries) {
        const input = this.getCellWriteValidationInput(write);
        if (input === null) continue;
        const target = this.resolveSheetCoord(this.state.sheets[write.sheetId], {
          row: write.row,
          col: write.col,
        });
        const validation = this.getDataValidationResult(
          write.sheetId,
          target,
          input,
          validationPreview?.candidates.get(`${write.sheetId}!${cellKey(write.row, write.col)}`),
          validationPreview?.document,
          validationNow,
        );
        if (!validation.valid && validation.behavior === "reject") {
          return {
            ok: false,
            error: this.createDataValidationError(write.sheetId, target, validation),
          };
        }
        if (!validation.valid && validation.behavior === "warn") {
          warnings.push(this.createDataValidationWarning(write.sheetId, target, validation));
        }
      }
    }

    const rebuildFormulaPlan = options.formulaPlan === "rebuild";
    const dirtyFormulaRoots = rebuildFormulaPlan ? null : new Set<string>();
    const dirtyPivotSourceCells = Object.keys(this.state.pivotSources).length > 0
      ? new Set<string>()
      : null;
    const mutationOptions: DocumentMutationOptions = {
      ...options,
      ...(dirtyPivotSourceCells ? { dirtyPivotSourceCells } : {}),
    };
    if (dirtyFormulaRoots) {
      mutationOptions.dirtyFormulaRoots = dirtyFormulaRoots;
    }
    const parsedInputCaches = entries.length >= MIN_BULK_CELL_WRITE_COUNT
      ? {
          canonical: new Map<string, CellData>(),
          user: new Map<string, CellData>(),
        }
      : null;
    const parseBatchCellInput = (
      input: string,
      parseOptions: ParseCellInputOptions = {},
    ): CellData => {
      if (!parsedInputCaches || parseOptions.format !== undefined) {
        return this.parseCellInput(input, parseOptions);
      }
      const cache = parseOptions.formulaMode === "canonical"
        ? parsedInputCaches.canonical
        : parsedInputCaches.user;
      const cached = cache.get(input);
      if (cached) return cloneDocumentCell(cached);

      const parsed = this.parseCellInput(input, parseOptions);
      if (cache.size < MAX_BATCH_PARSE_CACHE_SIZE) {
        cache.set(input, parsed);
      }
      return parsed;
    };

    this.updateDocument((document) => {
      const hasTables = Object.keys(document.tables).length > 0;
      const tableBoundsBySheet = new Map<string, RectBounds[]>();
      for (const table of Object.values(document.tables)) {
        const bounds = tableBoundsBySheet.get(table.sheetId) ?? [];
        bounds.push(normalizeBounds(table.range));
        tableBoundsBySheet.set(table.sheetId, bounds);
      }
      const headerSyncTargets: Array<{ sheetId: string; coord: CellCoord }> = [];
      const autoExpansionTargets: TableAutoExpansionCellEdit[] = [];

      for (const write of entries) {
        const sheet = document.sheets[write.sheetId];
        if (!sheet) continue;

        const key = cellKey(write.row, write.col);
        dirtyPivotSourceCells?.add(`${write.sheetId}!${key}`);
        if (dirtyFormulaRoots && write.kind !== "format") {
          dirtyFormulaRoots.add(`${write.sheetId}!${key}`);
        }

        switch (write.kind) {
          case "input": {
            const previous = sheet.cells[key];
            sheet.cells[key] = applyCellWriteHyperlink(
              parseBatchCellInput(write.input, {
                format: write.format,
                formulaMode: write.formulaMode,
              }),
              previous,
              write,
            );
            if (!rebuildFormulaPlan) {
              this.syncFormulaPlanCell(document, write.sheetId, key);
            }
            if (hasTables) {
              headerSyncTargets.push({ sheetId: write.sheetId, coord: write });
              autoExpansionTargets.push({ sheetId: write.sheetId, coord: write });
            }
            break;
          }
          case "literal-value": {
            const previous = sheet.cells[key];
            const format = cloneCellFormat(write.format);
            const input = write.source?.kind === "text"
              && isFormulaInput(write.input)
              ? `'${write.input}`
              : write.input;
            sheet.cells[key] = applyCellWriteHyperlink(
              {
                input,
                value: clonePivotCellValue(write.value),
                ...(write.source ? { source: { ...write.source } } : {}),
                ...(format ? { format } : {}),
              },
              previous,
              write,
            );
            if (!rebuildFormulaPlan) {
              this.syncFormulaPlanCell(document, write.sheetId, key);
            }
            if (hasTables) {
              headerSyncTargets.push({ sheetId: write.sheetId, coord: write });
              autoExpansionTargets.push({ sheetId: write.sheetId, coord: write });
            }
            break;
          }
          case "value-input": {
            const previous = sheet.cells[key];
            sheet.cells[key] = applyCellWriteHyperlink(
              parseBatchCellInput(
                this.resolveValuePasteInput(write.displayText, write.fallback),
                { format: write.format },
              ),
              previous,
              write,
            );
            if (!rebuildFormulaPlan) {
              this.syncFormulaPlanCell(document, write.sheetId, key);
            }
            if (hasTables) {
              headerSyncTargets.push({ sheetId: write.sheetId, coord: write });
              autoExpansionTargets.push({ sheetId: write.sheetId, coord: write });
            }
            break;
          }
          case "clear-input": {
            const existing = sheet.cells[key];
            if (!existing) break;

            const format = cloneCellFormat(existing.format);
            const retainsValidationCell = Boolean(getDataValidationRuleForCoord(
              sheet.dataValidationRules,
              write,
            ));
            const retainsTableCell = tableBoundsBySheet.get(write.sheetId)?.some(
              (bounds) => boundsContainCoord(bounds, write),
            ) ?? false;
            if (format || retainsValidationCell || retainsTableCell) {
              sheet.cells[key] = {
                input: "",
                value: null,
                ...(format ? { format } : {}),
              };
            } else {
              delete sheet.cells[key];
            }
            if (!rebuildFormulaPlan) {
              this.syncFormulaPlanCell(document, write.sheetId, key);
            }
            if (hasTables) {
              headerSyncTargets.push({ sheetId: write.sheetId, coord: write });
            }
            break;
          }
          case "delete": {
            if (!sheet.cells[key]) break;
            delete sheet.cells[key];
            if (!rebuildFormulaPlan) {
              this.syncFormulaPlanCell(document, write.sheetId, key);
            }
            if (hasTables) {
              headerSyncTargets.push({ sheetId: write.sheetId, coord: write });
            }
            break;
          }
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

      if (hasTables) {
        this.syncTableCellWriteMutations(
          document,
          headerSyncTargets,
          autoExpansionTargets,
          !rebuildFormulaPlan,
        );
      }
      this.applyBorderEdgePatches(document, borderEdgePatches);
    }, mutationOptions);
    return warnings.length > 0 ? { ok: true, warnings } : { ok: true };
  }

  /**
   * Creates a detached staging task so a host can cooperatively prepare a
   * large batch while keeping the eventual workbook commit atomic.
   */
  createPreparedCellInputBatchTask(
    sheetId: string,
    start: CellCoord,
    batch: PreparedCellInputBatch,
  ): PreparedCellInputBatchTask {
    const originalCells = this.state.sheets[sheetId]?.cells;
    const canReplaceWholeCellMap = Object.keys(originalCells ?? {}).length === 0;
    const stagedCells: Record<string, CellData> = {};
    const deletedKeys: string[] = [];
    let rowOffset = 0;
    let colOffset = 0;
    let index = 0;
    const canStage = this.canUsePreparedCellInputFastPath(sheetId, start, batch);
    let complete = batch.rowLengths.length === 0 || !canStage;
    let committed = false;

    const prepareNext = (maxCells: number): boolean => {
      if (complete) return true;
      const limit = Number.isFinite(maxCells)
        ? Math.max(1, Math.floor(maxCells))
        : Number.MAX_SAFE_INTEGER;
      let preparedCount = 0;
      while (rowOffset < batch.rowLengths.length && preparedCount < limit) {
        const rowLength = batch.rowLengths[rowOffset] ?? 0;
        if (colOffset >= rowLength) {
          rowOffset += 1;
          colOffset = 0;
          continue;
        }
        const kind = batch.kinds[index];
        const key = cellKey(start.row + rowOffset, start.col + colOffset);
        const cell = (
          kind === PREPARED_CELL_INPUT_KIND.blank
            ? null
            : kind === PREPARED_CELL_INPUT_KIND.formula
              ? this.parseCellInput(getPreparedCellInput(batch, index))
              : createPreparedLiteralCellData(batch, index)
        );
        if (cell) {
          stagedCells[key] = cell;
        } else {
          deletedKeys.push(key);
        }
        index += 1;
        colOffset += 1;
        preparedCount += 1;
      }
      while (
        rowOffset < batch.rowLengths.length
        && colOffset >= (batch.rowLengths[rowOffset] ?? 0)
      ) {
        rowOffset += 1;
        colOffset = 0;
      }
      complete = rowOffset >= batch.rowLengths.length;
      return complete;
    };

    return {
      prepareNext,
      commit: (): CellWriteResult => {
        if (committed) return { ok: true };
        committed = true;
        if (
          !canStage
          || !this.canUsePreparedCellInputFastPath(sheetId, start, batch)
        ) {
          return this.writePreparedCellInputBatch(sheetId, start, batch);
        }
        while (!prepareNext(Number.POSITIVE_INFINITY)) {
          // Infinite preparation completes in one iteration.
        }
        const rowCount = batch.rowLengths.length;
        const bounds = normalizeBounds({
          start,
          end: {
            row: start.row + rowCount - 1,
            col: start.col + Math.max(batch.columnCount, 1) - 1,
          },
        });
        this.updateDocument((document) => {
          const targetSheet = document.sheets[sheetId];
          if (!targetSheet) return;
          if (
            canReplaceWholeCellMap
            && targetSheet.cells === originalCells
            && Object.keys(targetSheet.cells).length === 0
          ) {
            targetSheet.cells = stagedCells;
          } else {
            for (const key in stagedCells) {
              targetSheet.cells[key] = stagedCells[key]!;
            }
            for (const key of deletedKeys) {
              delete targetSheet.cells[key];
            }
          }
          this.expandSheetGridSizeInDocument(
            document,
            sheetId,
            bounds.bottomRight.row + 1,
            bounds.bottomRight.col + 1,
          );
        }, this.getPreparedCellInputMutationOptions(sheetId, bounds, batch));
        return { ok: true };
      },
    };
  }

  /**
   * Commits a compact worker-prepared rectangular input batch. Plain sheets
   * take a direct single-transaction path; semantic features that require
   * per-cell validation or table coordination fall back to `writeCells`.
   */
  writePreparedCellInputBatch(
    sheetId: string,
    start: CellCoord,
    batch: PreparedCellInputBatch,
  ): CellWriteResult {
    const rowCount = batch.rowLengths.length;
    if (rowCount === 0) return { ok: true };
    const sheet = this.state.sheets[sheetId];
    if (!sheet) return { ok: true };
    const bounds = normalizeBounds({
      start,
      end: {
        row: start.row + rowCount - 1,
        col: start.col + Math.max(batch.columnCount, 1) - 1,
      },
    });
    const needsSemanticFallback = !this.canUsePreparedCellInputFastPath(
      sheetId,
      start,
      batch,
    );

    if (needsSemanticFallback) {
      const writes: CellWrite[] = [];
      let index = 0;
      for (let rowOffset = 0; rowOffset < rowCount; rowOffset++) {
        const rowLength = batch.rowLengths[rowOffset] ?? 0;
        for (let colOffset = 0; colOffset < rowLength; colOffset++, index++) {
          const row = start.row + rowOffset;
          const col = start.col + colOffset;
          const kind = batch.kinds[index];
          if (kind === PREPARED_CELL_INPUT_KIND.blank) {
            if (this.getCellData(sheetId, row, col)) {
              writes.push({ kind: "delete", sheetId, row, col });
            }
            continue;
          }
          if (kind === PREPARED_CELL_INPUT_KIND.formula) {
            writes.push({
              kind: "input",
              sheetId,
              row,
              col,
              input: getPreparedCellInput(batch, index),
              hyperlink: null,
            });
            continue;
          }
          const cell = createPreparedLiteralCellData(batch, index);
          const source = cell.source?.kind === "formula" ? undefined : cell.source;
          writes.push({
            kind: "literal-value",
            sheetId,
            row,
            col,
            input: cell.input,
            value: cell.value,
            hyperlink: null,
            ...(source ? { source } : {}),
            ...(cell.format ? { format: cell.format } : {}),
          });
        }
      }
      return this.writeCells(writes, { formulaPlan: "rebuild" });
    }

    this.updateDocument((document) => {
      const targetSheet = document.sheets[sheetId];
      if (!targetSheet) return;
      let index = 0;
      for (let rowOffset = 0; rowOffset < rowCount; rowOffset++) {
        const rowLength = batch.rowLengths[rowOffset] ?? 0;
        for (let colOffset = 0; colOffset < rowLength; colOffset++, index++) {
          const key = cellKey(start.row + rowOffset, start.col + colOffset);
          const kind = batch.kinds[index];
          if (kind === PREPARED_CELL_INPUT_KIND.blank) {
            delete targetSheet.cells[key];
          } else if (kind === PREPARED_CELL_INPUT_KIND.formula) {
            targetSheet.cells[key] = this.parseCellInput(
              getPreparedCellInput(batch, index),
            );
          } else {
            targetSheet.cells[key] = createPreparedLiteralCellData(batch, index);
          }
        }
      }
      this.expandSheetGridSizeInDocument(
        document,
        sheetId,
        bounds.bottomRight.row + 1,
        bounds.bottomRight.col + 1,
      );
    }, this.getPreparedCellInputMutationOptions(sheetId, bounds, batch));
    return { ok: true };
  }

  private getPreparedCellInputMutationOptions(
    sheetId: string,
    bounds: RectBounds,
    batch: PreparedCellInputBatch,
  ): DocumentMutationOptions {
    const hasTrackedFormulas = Object.values(this.formulaRecalcPlan.formulas)
      .some((formulas) => Object.keys(formulas).length > 0)
      || Object.values(this.formulaRecalcPlan.parseErrors)
        .some((errors) => Object.keys(errors).length > 0);
    const containsFormulaInput = batch.kinds.includes(
      PREPARED_CELL_INPUT_KIND.formula,
    );
    const needsFormulaWork = hasTrackedFormulas || containsFormulaInput;
    return {
      dirtyPivotSourceRanges: [{ sheetId, range: boundsToRegion(bounds) }],
      formulaPlan: needsFormulaWork ? "rebuild" : "preserve",
      recalc: needsFormulaWork,
    };
  }

  private canUsePreparedCellInputFastPath(
    sheetId: string,
    start: CellCoord,
    batch: PreparedCellInputBatch,
  ): boolean {
    const sheet = this.state.sheets[sheetId];
    if (!sheet || batch.rowLengths.length === 0) return false;
    const bounds = normalizeBounds({
      start,
      end: {
        row: start.row + batch.rowLengths.length - 1,
        col: start.col + Math.max(batch.columnCount, 1) - 1,
      },
    });
    return (sheet.dataValidationRules?.length ?? 0) === 0
      && !Object.values(this.state.tables).some((table) => table.sheetId === sheetId)
      && !this.hasPivotGeneratedRegionIntersection(sheetId, bounds);
  }

  /**
   * Clears the input and computed value for each provided cell coordinate.
   */
  clearCells(sheetId: string, coords: Iterable<CellCoord>): CellWriteResult {
    const sheet = this.state.sheets[sheetId];
    const uniqueTargets = new Map<string, CellCoord>();
    for (const coord of coords) {
      const target = this.resolveSheetCoord(sheet, coord);
      uniqueTargets.set(cellKey(target.row, target.col), target);
    }
    const writes = [...uniqueTargets.values()].map((target) => ({
      kind: "clear-input" as const,
      sheetId,
      row: target.row,
      col: target.col,
    }));
    return this.writeCells(writes, {
      formulaPlan: writes.length >= MIN_BULK_CELL_WRITE_COUNT
        ? "rebuild"
        : "preserve",
    });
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
    }, {
      recalc: false,
      dirtyPivotSourceCells: targets.map(
        (target) => `${sheetId}!${cellKey(target.row, target.col)}`,
      ),
    });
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
    }, {
      recalc: false,
      dirtyPivotSourceCells: entries.map((patch) => {
        const target = this.resolveSheetCoord(sheet, patch.coord);
        return `${sheetId}!${cellKey(target.row, target.col)}`;
      }),
    });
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

    if (input.scope && !this.isValidConditionalFormatPivotScope(sheetId, input.scope)) {
      return null;
    }
    const id = input.id?.trim() || this.nextConditionalFormatRuleId();
    const rule = this.normalizeConditionalFormatRule({
      ...input,
      ranges: input.scope
        ? this.pivotOrchestrator.resolveConditionalFormatScope(sheetId, input.scope)
        : input.ranges,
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
    if (input.scope && !this.isValidConditionalFormatPivotScope(sheetId, input.scope)) {
      return false;
    }

    const nextRule = this.normalizeConditionalFormatRule({
      ...input,
      ranges: input.scope
        ? this.pivotOrchestrator.resolveConditionalFormatScope(sheetId, input.scope)
        : input.ranges,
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
        .flatMap((rule) => {
          const removeScopedRule = rule.scope && rule.ranges.some((range) => (
            clearBounds.some((bounds) => (
              intersectBounds(normalizeBounds(range), bounds) !== null
            ))
          ));
          if (removeScopedRule) return [];
          const nextRanges = rule.scope
            ? rule.ranges
            : rule.ranges.flatMap((range) => (
                subtractConditionalFormatRange(range, clearBounds)
              ));
          return nextRanges.length > 0 || rule.scope
            ? [{ ...rule, ranges: nextRanges }]
            : [];
        });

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
    const entries = [...patches].map((patch) => ({ ...patch, sheetId }));
    const rejection = this.rejectProtectedPivotCellWrites(
      this.getBorderEdgePatchTargets(entries),
    );
    if (rejection) return rejection;

    this.updateDocument((document) => {
      this.applyBorderEdgePatches(document, entries);
    }, { recalc: false });
    return { ok: true };
  }

  private getBorderEdgePatchTargets(
    entries: readonly SheetBorderEdgePatch[],
  ): Array<{ sheetId: string; row: number; col: number }> {
    return entries.flatMap((patch) => {
      const edge = parseBorderEdgeKey(patch.key);
      if (!edge) return [];
      const owners: BorderEdgeOwner[] = patch.owner
        ? [patch.owner]
        : ["start", "end"];
      return owners.flatMap((owner) => {
        const coord = getOwnerCellForBorderEdge(edge, owner);
        return coord
          ? [{ sheetId: patch.sheetId, row: coord.row, col: coord.col }]
          : [];
      });
    });
  }

  private applyBorderEdgePatches(
    document: SpreadsheetDocumentState,
    entries: readonly SheetBorderEdgePatch[],
  ): void {
    const mergedPatches = new Map<string, SheetBorderEdgePatch>();
    for (const patch of entries) {
      mergedPatches.set(`${patch.sheetId}:${patch.key}:${patch.owner ?? "both"}`, {
        ...patch,
        style: patch.style ? createBorderStyle(patch.style) : null,
      });
    }

    for (const patch of mergedPatches.values()) {
      const sheet = document.sheets[patch.sheetId];
      if (!sheet) continue;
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

  createPivotSlicerSheetObject(
    sheetId: string,
    options: CreatePivotSlicerSheetObjectOptions,
  ): SheetObject | null {
    if (!this.state.sheets[sheetId]) return null;

    const pivotTable = this.state.pivotTables[options.pivotTableId];
    if (!pivotTable) return null;
    const sourceMembers = this.getPivotSlicerFieldMembers(
      pivotTable.id,
      options.fieldId,
    );
    if (!sourceMembers) return null;
    if (
      options.presentation === "timeline"
      && !isPivotTimelineFieldKind(sourceMembers.fieldKind)
    ) {
      return null;
    }

    const anchor = normalizeSheetObjectAnchor(options.anchor);
    if (!anchor) return null;

    const id = this.nextSheetObjectId();
    const object: SheetObject = {
      id,
      kind: "slicer",
      name: options.name?.trim() || sourceMembers.fieldName,
      sheetId,
      anchor,
      zIndex: this.getNextSheetObjectZIndex(sheetId),
      slicer: {
        sourceId: pivotTable.sourceId,
        fieldId: options.fieldId,
        pivotTableIds: [pivotTable.id],
        ...(options.presentation === "timeline"
          ? {
              presentation: "timeline" as const,
              timelineLevel: isPivotTimelineLevel(options.timelineLevel)
                ? options.timelineLevel
                : "month",
            }
          : {}),
      },
    };

    this.updateDocument((document) => {
      if (!document.sheets[sheetId]) return;
      document.sheetObjects[id] = cloneSheetObject(object);
    }, { recalc: false, reapplyFilters: false });

    return cloneSheetObject(object);
  }

  createPivotTimelineSheetObject(
    sheetId: string,
    options: Omit<CreatePivotSlicerSheetObjectOptions, "presentation">,
  ): SheetObject | null {
    return this.createPivotSlicerSheetObject(sheetId, {
      ...options,
      presentation: "timeline",
    });
  }

  setPivotTimelineLevel(
    objectId: string,
    level: PivotTimelineLevel,
  ): SheetObject | null {
    if (!isPivotTimelineLevel(level)) return null;
    const object = this.state.sheetObjects[objectId];
    if (
      !object
      || object.kind !== "slicer"
      || object.slicer.presentation !== "timeline"
    ) {
      return null;
    }
    if (object.slicer.timelineLevel === level) return cloneSheetObject(object);

    let updated: SheetObject | null = null;
    this.updateDocument((document) => {
      const current = document.sheetObjects[objectId];
      if (
        !current
        || current.kind !== "slicer"
        || current.slicer.presentation !== "timeline"
      ) {
        return;
      }
      updated = {
        ...current,
        slicer: {
          ...current.slicer,
          pivotTableIds: [...current.slicer.pivotTableIds],
          timelineLevel: level,
          ...(current.slicer.selectedMemberKeys
            ? { selectedMemberKeys: [...current.slicer.selectedMemberKeys] }
            : {}),
        },
      };
      document.sheetObjects[objectId] = cloneSheetObject(updated);
    }, { recalc: false, reapplyFilters: false });
    return updated ? cloneSheetObject(updated) : null;
  }

  setPivotSlicerSelection(
    objectId: string,
    selectedMemberKeys: readonly string[] | null,
  ): SheetObject | null {
    const object = this.state.sheetObjects[objectId];
    if (!object || object.kind !== "slicer") return null;
    const pivotTables = object.slicer.pivotTableIds.map(
      (pivotTableId) => this.state.pivotTables[pivotTableId],
    );
    if (
      pivotTables.length === 0
      || pivotTables.some((pivotTable) => (
        !pivotTable || pivotTable.sourceId !== object.slicer.sourceId
      ))
    ) {
      return null;
    }
    const primaryPivotTable = pivotTables[0]!;

    const sourceMembers = this.getPivotSlicerFieldMembers(
      primaryPivotTable.id,
      object.slicer.fieldId,
    );
    if (!sourceMembers) return null;

    const memberByKey = new Map(
      sourceMembers.members.map((member) => [member.key, member] as const),
    );
    const requestedKeys = selectedMemberKeys === null
      ? sourceMembers.members.map((member) => member.key)
      : [...new Set(selectedMemberKeys)];
    if (
      requestedKeys.length === 0
      || requestedKeys.some((key) => !memberByKey.has(key))
    ) {
      return null;
    }
    const requestedKeySet = new Set(requestedKeys);
    const canonicalKeys = sourceMembers.members
      .filter((member) => requestedKeySet.has(member.key))
      .map((member) => member.key);
    const normalizedKeys = canonicalKeys.length === sourceMembers.members.length
      ? undefined
      : canonicalKeys;
    if (
      stringArraysEqual(
        object.slicer.selectedMemberKeys,
        normalizedKeys,
      )
    ) {
      return cloneSheetObject(object);
    }

    const definitions = new Map(
      pivotTables.map((pivotTable) => [
        pivotTable!.id,
        this.withPivotSlicerFilter(
          pivotTable!.definition,
          object,
          normalizedKeys,
          sourceMembers.members,
        ),
      ] as const),
    );
    let updated: SheetObject | null = null;
    const refresh = this.pivotOrchestrator.updateDefinitionsAtomically(
      definitions,
      (document) => {
        const current = document.sheetObjects[objectId];
        if (!current || current.kind !== "slicer") return;
        const slicer: PivotSlicerSheetObjectSpec = {
          ...current.slicer,
          pivotTableIds: [...current.slicer.pivotTableIds],
          ...(normalizedKeys ? { selectedMemberKeys: [...normalizedKeys] } : {}),
        };
        if (!normalizedKeys) delete slicer.selectedMemberKeys;
        updated = {
          ...current,
          slicer,
        };
        document.sheetObjects[objectId] = cloneSheetObject(updated);
      },
    );
    if (!refresh.ok) return null;

    return updated ? cloneSheetObject(updated) : null;
  }

  setPivotSlicerSelectionAsync(
    objectId: string,
    selectedMemberKeys: readonly string[] | null,
  ): PivotSlicerMutationTask {
    const object = this.state.sheetObjects[objectId];
    if (!object || object.kind !== "slicer") {
      return this.createCompletedPivotSlicerMutationTask({
        ok: false,
        code: "invalidSlicerMutation",
      });
    }
    const pivotTables = object.slicer.pivotTableIds.map(
      (pivotTableId) => this.state.pivotTables[pivotTableId],
    );
    if (
      pivotTables.length === 0
      || pivotTables.some((pivotTable) => (
        !pivotTable || pivotTable.sourceId !== object.slicer.sourceId
      ))
    ) {
      return this.createCompletedPivotSlicerMutationTask({
        ok: false,
        code: "invalidSlicerMutation",
      });
    }
    const primaryPivotTable = pivotTables[0]!;
    const sourceMembers = this.getPivotSlicerFieldMembers(
      primaryPivotTable.id,
      object.slicer.fieldId,
    );
    if (!sourceMembers) {
      return this.createCompletedPivotSlicerMutationTask({
        ok: false,
        code: "invalidSlicerMutation",
      });
    }
    const memberByKey = new Map(
      sourceMembers.members.map((member) => [member.key, member] as const),
    );
    const requestedKeys = selectedMemberKeys === null
      ? sourceMembers.members.map((member) => member.key)
      : [...new Set(selectedMemberKeys)];
    if (
      requestedKeys.length === 0
      || requestedKeys.some((key) => !memberByKey.has(key))
    ) {
      return this.createCompletedPivotSlicerMutationTask({
        ok: false,
        code: "invalidSlicerMutation",
      });
    }
    const requestedKeySet = new Set(requestedKeys);
    const canonicalKeys = sourceMembers.members
      .filter((member) => requestedKeySet.has(member.key))
      .map((member) => member.key);
    const normalizedKeys = canonicalKeys.length === sourceMembers.members.length
      ? undefined
      : canonicalKeys;
    if (stringArraysEqual(object.slicer.selectedMemberKeys, normalizedKeys)) {
      return this.createCompletedPivotSlicerMutationTask({
        ok: true,
        changed: false,
        object: cloneSheetObject(object),
      });
    }
    const mutationTarget = cloneSheetObject(object) as Extract<
      SheetObject,
      { kind: "slicer" }
    >;

    const definitions = new Map(
      pivotTables.map((pivotTable) => [
        pivotTable!.id,
        this.withPivotSlicerFilter(
          pivotTable!.definition,
          object,
          normalizedKeys,
          sourceMembers.members,
        ),
      ] as const),
    );
    let updated: SheetObject | null = null;
    const refresh = this.pivotOrchestrator.updateDefinitionsAtomicallyAsync(
      definitions,
      this.pivotComputationExecutor,
      (document) => {
        const current = document.sheetObjects[objectId];
        if (!current || current.kind !== "slicer") return;
        const slicer: PivotSlicerSheetObjectSpec = {
          ...current.slicer,
          pivotTableIds: [...current.slicer.pivotTableIds],
          ...(normalizedKeys ? { selectedMemberKeys: [...normalizedKeys] } : {}),
        };
        if (!normalizedKeys) delete slicer.selectedMemberKeys;
        updated = { ...current, slicer };
        document.sheetObjects[objectId] = cloneSheetObject(updated);
      },
      (document) => isCurrentPivotSlicerMutationTarget(
        document.sheetObjects[objectId],
        mutationTarget,
      ),
    );
    return {
      cancel: () => refresh.cancel(),
      result: refresh.result.then((result): PivotSlicerMutationResult => {
        if (!result.ok) {
          return {
            ok: false,
            code: "pivotRefreshFailed",
            error: result.error,
          };
        }
        return updated
          ? { ok: true, changed: true, object: cloneSheetObject(updated) }
          : { ok: false, code: "invalidSlicerMutation" };
      }),
    };
  }

  setPivotSlicerConnections(
    objectId: string,
    pivotTableIds: readonly string[],
  ): SheetObject | null {
    const object = this.state.sheetObjects[objectId];
    if (!object || object.kind !== "slicer") return null;
    const canonicalPivotTableIds = [...new Set(pivotTableIds)].sort((left, right) => (
      left.localeCompare(right)
    ));
    if (canonicalPivotTableIds.length === 0) return null;

    const nextPivotTables = canonicalPivotTableIds.map(
      (pivotTableId) => this.state.pivotTables[pivotTableId],
    );
    if (nextPivotTables.some((pivotTable) => (
      !pivotTable
      || pivotTable.sourceId !== object.slicer.sourceId
      || !isPivotSlicerConnectionCompatible(
        this.getPivotSlicerFieldMembers(
          pivotTable.id,
          object.slicer.fieldId,
        ),
        object.slicer.presentation,
      )
    ))) {
      return null;
    }
    if (stringArraysEqual(
      [...object.slicer.pivotTableIds].sort((left, right) => left.localeCompare(right)),
      canonicalPivotTableIds,
    )) {
      return cloneSheetObject(object);
    }

    const updateObject = (document: SpreadsheetDocumentState): void => {
      const current = document.sheetObjects[objectId];
      if (!current || current.kind !== "slicer") return;
      current.slicer = {
        ...current.slicer,
        pivotTableIds: canonicalPivotTableIds,
        ...(current.slicer.selectedMemberKeys
          ? { selectedMemberKeys: [...current.slicer.selectedMemberKeys] }
          : {}),
      };
    };
    if (!object.slicer.selectedMemberKeys) {
      this.updateDocument(updateObject, { recalc: false, reapplyFilters: false });
      return this.getSheetObject(objectId) ?? null;
    }

    const nextConnectionIds = new Set(canonicalPivotTableIds);
    const affectedPivotTableIds = new Set([
      ...object.slicer.pivotTableIds,
      ...canonicalPivotTableIds,
    ]);
    const definitions = new Map<string, PivotDefinition>();
    for (const pivotTableId of [...affectedPivotTableIds].sort()) {
      const pivotTable = this.state.pivotTables[pivotTableId];
      if (!pivotTable) continue;
      if (!nextConnectionIds.has(pivotTableId)) {
        definitions.set(pivotTableId, {
          ...pivotTable.definition,
          filters: pivotTable.definition.filters.filter((filter) => (
            filter.kind !== "slicerItems" || filter.slicerId !== object.id
          )),
        });
        continue;
      }
      const sourceMembers = this.getPivotSlicerFieldMembers(
        pivotTableId,
        object.slicer.fieldId,
      );
      if (!sourceMembers) return null;
      definitions.set(
        pivotTableId,
        this.withPivotSlicerFilter(
          pivotTable.definition,
          object,
          object.slicer.selectedMemberKeys,
          sourceMembers.members,
        ),
      );
    }
    const updated = this.pivotOrchestrator.updateDefinitionsAtomically(
      definitions,
      updateObject,
    );
    return updated.ok ? this.getSheetObject(objectId) ?? null : null;
  }

  setPivotSlicerConnectionsAsync(
    objectId: string,
    pivotTableIds: readonly string[],
  ): PivotSlicerMutationTask {
    const object = this.state.sheetObjects[objectId];
    if (!object || object.kind !== "slicer") {
      return this.createCompletedPivotSlicerMutationTask({
        ok: false,
        code: "invalidSlicerMutation",
      });
    }
    const canonicalPivotTableIds = [...new Set(pivotTableIds)].sort(
      (left, right) => left.localeCompare(right),
    );
    if (canonicalPivotTableIds.length === 0) {
      return this.createCompletedPivotSlicerMutationTask({
        ok: false,
        code: "invalidSlicerMutation",
      });
    }
    const nextPivotTables = canonicalPivotTableIds.map(
      (pivotTableId) => this.state.pivotTables[pivotTableId],
    );
    if (nextPivotTables.some((pivotTable) => (
      !pivotTable
      || pivotTable.sourceId !== object.slicer.sourceId
      || !isPivotSlicerConnectionCompatible(
        this.getPivotSlicerFieldMembers(pivotTable.id, object.slicer.fieldId),
        object.slicer.presentation,
      )
    ))) {
      return this.createCompletedPivotSlicerMutationTask({
        ok: false,
        code: "invalidSlicerMutation",
      });
    }
    if (stringArraysEqual(
      [...object.slicer.pivotTableIds].sort((left, right) => left.localeCompare(right)),
      canonicalPivotTableIds,
    )) {
      return this.createCompletedPivotSlicerMutationTask({
        ok: true,
        changed: false,
        object: cloneSheetObject(object),
      });
    }
    const mutationTarget = cloneSheetObject(object) as Extract<
      SheetObject,
      { kind: "slicer" }
    >;

    const updateObject = (document: SpreadsheetDocumentState): void => {
      const current = document.sheetObjects[objectId];
      if (!current || current.kind !== "slicer") return;
      current.slicer = {
        ...current.slicer,
        pivotTableIds: canonicalPivotTableIds,
        ...(current.slicer.selectedMemberKeys
          ? { selectedMemberKeys: [...current.slicer.selectedMemberKeys] }
          : {}),
      };
    };
    if (!object.slicer.selectedMemberKeys) {
      this.updateDocument(updateObject, { recalc: false, reapplyFilters: false });
      const updated = this.getSheetObject(objectId);
      return this.createCompletedPivotSlicerMutationTask(updated
        ? { ok: true, changed: true, object: updated }
        : { ok: false, code: "invalidSlicerMutation" });
    }

    const nextConnectionIds = new Set(canonicalPivotTableIds);
    const affectedPivotTableIds = new Set([
      ...object.slicer.pivotTableIds,
      ...canonicalPivotTableIds,
    ]);
    const definitions = new Map<string, PivotDefinition>();
    for (const pivotTableId of [...affectedPivotTableIds].sort()) {
      const pivotTable = this.state.pivotTables[pivotTableId];
      if (!pivotTable) continue;
      if (!nextConnectionIds.has(pivotTableId)) {
        definitions.set(pivotTableId, {
          ...pivotTable.definition,
          filters: pivotTable.definition.filters.filter((filter) => (
            filter.kind !== "slicerItems" || filter.slicerId !== object.id
          )),
        });
        continue;
      }
      const sourceMembers = this.getPivotSlicerFieldMembers(
        pivotTableId,
        object.slicer.fieldId,
      );
      if (!sourceMembers) {
        return this.createCompletedPivotSlicerMutationTask({
          ok: false,
          code: "invalidSlicerMutation",
        });
      }
      definitions.set(
        pivotTableId,
        this.withPivotSlicerFilter(
          pivotTable.definition,
          object,
          object.slicer.selectedMemberKeys,
          sourceMembers.members,
        ),
      );
    }
    const refresh = this.pivotOrchestrator.updateDefinitionsAtomicallyAsync(
      definitions,
      this.pivotComputationExecutor,
      updateObject,
      (document) => isCurrentPivotSlicerMutationTarget(
        document.sheetObjects[objectId],
        mutationTarget,
      ),
    );
    return {
      cancel: () => refresh.cancel(),
      result: refresh.result.then((result): PivotSlicerMutationResult => {
        if (!result.ok) {
          return {
            ok: false,
            code: "pivotRefreshFailed",
            error: result.error,
          };
        }
        const updated = this.getSheetObject(objectId);
        return updated
          ? { ok: true, changed: true, object: updated }
          : { ok: false, code: "invalidSlicerMutation" };
      }),
    };
  }

  private createCompletedPivotSlicerMutationTask(
    result: PivotSlicerMutationResult,
  ): PivotSlicerMutationTask {
    return {
      cancel(): void {},
      result: Promise.resolve(result),
    };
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

  createPivotChartSheetObject(
    sheetId: string,
    options: CreatePivotChartSheetObjectOptions,
  ): SheetObject | null {
    const pivotTable = this.state.pivotTables[options.pivotTableId];
    const resultState = this.pivotOrchestrator.getResultState(
      options.pivotTableId,
    );
    const source = {
      kind: "pivotTableResult" as const,
      orientation: "columns" as const,
      pivotTableId: options.pivotTableId,
    };
    if (
      !pivotTable
      || !resultState
      || !resolvePivotChartData(
        source,
        resultState,
        this.numericBackend,
        this.getPivotMemberDisplayOptions(),
      )
    ) {
      return null;
    }
    return this.createChartSheetObject(sheetId, {
      anchor: options.anchor,
      chart: {
        pivotChart: true,
        source,
        title: options.title?.trim() || pivotTable.name,
        type: options.type ?? "column",
      },
      name: options.name?.trim()
        || `PivotChart ${this.sheetObjectCounter + 1}`,
    });
  }

  updateChartSpec(objectId: string, spec: ChartSheetObjectSpec): SheetObject | null {
    const current = this.state.sheetObjects[objectId];
    if (!current || current.kind !== "chart") return null;
    const chart = normalizeChartSpec({
      ...(current.chart ?? {}),
      ...spec,
    });
    if (
      (current.chart?.pivotChart && !chart.pivotChart && spec.pivotChart !== false)
      || (chart.pivotChart && !this.isValidPivotChartConfiguration(current, chart))
    ) {
      return null;
    }

    let updated: SheetObject | null = null;
    this.updateDocument((document) => {
      const object = document.sheetObjects[objectId];
      if (!object || object.kind !== "chart") return;

      updated = {
        ...object,
        chart,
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
        data = this.resolveNamedRangeChartData(source, chart.dataOptions, object.sheetId);
        break;
      case "pivotTableResult":
        data = chart.pivotChart
          ? (() => {
              const state = this.pivotOrchestrator.getResultState(
                source.pivotTableId,
              );
              return state
                ? resolvePivotChartData(
                    source,
                    state,
                    this.numericBackend,
                    this.getPivotMemberDisplayOptions(),
                  )
                : null;
            })()
          : this.resolvePivotTableResultChartData(source, chart.dataOptions);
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
    if (duplicate.kind === "slicer") {
      duplicate.slicer = {
        ...duplicate.slicer,
        pivotTableIds: [...duplicate.slicer.pivotTableIds],
      };
      delete duplicate.slicer.selectedMemberKeys;
    }

    this.updateDocument((document) => {
      if (!document.sheets[source.sheetId]) return;
      document.sheetObjects[id] = cloneSheetObject(duplicate);
    }, { recalc: false, reapplyFilters: false });

    return cloneSheetObject(duplicate);
  }

  removeSheetObject(objectId: string): boolean {
    const object = this.state.sheetObjects[objectId];
    if (!object) return false;

    if (object.kind === "slicer" && object.slicer.selectedMemberKeys) {
      const definitions = new Map<string, PivotDefinition>();
      for (const pivotTableId of object.slicer.pivotTableIds) {
        const pivotTable = this.state.pivotTables[pivotTableId];
        if (!pivotTable) continue;
        definitions.set(pivotTable.id, {
          ...pivotTable.definition,
          filters: pivotTable.definition.filters.filter((filter) => (
            filter.kind !== "slicerItems" || filter.slicerId !== object.id
          )),
        });
      }
      if (definitions.size > 0) {
        return this.pivotOrchestrator.updateDefinitionsAtomically(
          definitions,
          (document) => {
            delete document.sheetObjects[objectId];
          },
        ).ok;
      }
    }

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
    const name = nextDefaultSheetName(
      this.state.sheets,
      this.state.sheetOrder.length + 1,
      this.workbookName,
    );
    const sheet = this.createSheet(id, name);

    this.updateDocument((document) => {
      document.sheets[id] = sheet;
      document.sheetOrder.push(id);
      this.rebuildFormulaPlan(document);
    });

    return id;
  }

  /**
   * Copies a worksheet and its sheet-owned durable entities into a workbook
   * insertion position. Workbook-scoped names remain shared references.
   */
  duplicateSheet(sheetId: string, targetIndex?: number): string | null {
    const sourceSheet = this.state.sheets[sheetId];
    const sourceIndex = this.state.sheetOrder.indexOf(sheetId);
    if (!sourceSheet || sourceIndex < 0) return null;

    const insertionIndex = targetIndex ?? sourceIndex + 1;
    if (
      !Number.isInteger(insertionIndex)
      || insertionIndex < 0
      || insertionIndex > this.state.sheetOrder.length
    ) {
      return null;
    }

    const snapshot = this.createDocumentSnapshot();
    const copiedSheetId = this.nextSheetId();
    const usedSheetNames = new Set(
      Object.values(snapshot.sheets).map((sheet) => sheet.name.toUpperCase()),
    );
    if (this.workbookName) {
      usedSheetNames.add(normalizeNamedRangeKey(this.workbookName));
    }
    const copiedSheetName = nextCopyName(sourceSheet.name, usedSheetNames, " (");
    const copiedSheet = cloneWorksheet(sourceSheet);
    copiedSheet.id = copiedSheetId;
    copiedSheet.name = copiedSheetName;
    copiedSheet.visibility = "visible";

    const rewriteRangeSheetName = (range: CellRange): void => {
      if (range.sheet === sourceSheet.name) range.sheet = copiedSheetName;
    };
    if (copiedSheet.filters?.range) {
      rewriteRangeSheetName(copiedSheet.filters.range);
    }
    for (const range of copiedSheet.printSettings?.printArea ?? []) {
      rewriteRangeSheetName(range);
    }

    const copiedTableIds = new Map<string, string>();
    const copiedTableNames = new Map<string, string>();
    const usedTableNames = new Set(
      [
        ...Object.values(snapshot.tables).map((table) => table.name.toUpperCase()),
        ...Object.values(snapshot.namedRanges).map((range) => range.name.toUpperCase()),
      ],
    );
    for (const sourceTable of Object.values(snapshot.tables)) {
      if (sourceTable.sheetId !== sheetId) continue;
      const copiedTableId = this.nextTableId();
      const copiedTableName = nextCopyName(sourceTable.name, usedTableNames, "_");
      copiedTableIds.set(sourceTable.id, copiedTableId);
      copiedTableNames.set(sourceTable.name, copiedTableName);
      usedTableNames.add(copiedTableName.toUpperCase());
      const copiedTable = cloneSpreadsheetTables({
        [sourceTable.id]: sourceTable,
      })[sourceTable.id]!;
      copiedTable.id = copiedTableId;
      copiedTable.name = copiedTableName;
      copiedTable.sheetId = copiedSheetId;
      rewriteRangeSheetName(copiedTable.range);
      snapshot.tables[copiedTableId] = copiedTable;
    }

    const copiedObjectIds = new Map<string, string>();
    for (const object of Object.values(snapshot.sheetObjects ?? {})) {
      if (object.sheetId === sheetId) {
        copiedObjectIds.set(object.id, this.nextSheetObjectId());
      }
    }

    let nextPivotNumber = Object.keys(snapshot.pivotTables ?? {}).reduce(
      (max, id) => {
        const match = id.match(/^pivot-table-(\d+)$/);
        return match ? Math.max(max, Number.parseInt(match[1]!, 10)) : max;
      },
      0,
    );
    const copiedPivotTableIds = new Map<string, string>();
    for (const pivotTable of Object.values(snapshot.pivotTables ?? {})) {
      if (pivotTable.sheetId !== sheetId) continue;
      let copiedPivotTableId: string;
      do {
        copiedPivotTableId = `pivot-table-${++nextPivotNumber}`;
      } while (snapshot.pivotTables?.[copiedPivotTableId]);
      copiedPivotTableIds.set(pivotTable.id, copiedPivotTableId);
    }

    const copiedPivotSourceIds = new Map<string, string>();
    for (const pivotTable of Object.values(snapshot.pivotTables ?? {})) {
      if (!copiedPivotTableIds.has(pivotTable.id)) continue;
      const source = snapshot.pivotSources?.[pivotTable.sourceId];
      if (!source) continue;
      const followsCopiedSheet = source.kind === "range"
        ? source.sheetId === sheetId
        : copiedTableIds.has(source.tableId);
      if (!followsCopiedSheet || copiedPivotSourceIds.has(source.id)) continue;

      const baseId = `${source.id}-copy-${copiedSheetId}`;
      let copiedSourceId = baseId;
      let suffix = 2;
      while (snapshot.pivotSources?.[copiedSourceId]) {
        copiedSourceId = `${baseId}-${suffix++}`;
      }
      copiedPivotSourceIds.set(source.id, copiedSourceId);
      const copiedSource = clonePivotSource(source);
      copiedSource.id = copiedSourceId;
      if (copiedSource.kind === "range") {
        copiedSource.sheetId = copiedSheetId;
        rewriteRangeSheetName(copiedSource.range);
      } else {
        copiedSource.tableId = copiedTableIds.get(copiedSource.tableId)
          ?? copiedSource.tableId;
      }
      snapshot.pivotSources![copiedSourceId] = copiedSource;
    }

    const rewriteCopiedFormula = (formula: string): string => {
      let nextFormula = renameSheetRefsInFormula(
        formula,
        sourceSheet.name,
        copiedSheetName,
      );
      for (const [sourceTableName, copiedTableName] of copiedTableNames) {
        nextFormula = renameTableRefsInFormula(
          nextFormula,
          sourceTableName,
          copiedTableName,
        );
      }
      return nextFormula;
    };

    for (const cell of Object.values(copiedSheet.cells)) {
      const nextInput = rewriteCopiedFormula(cell.input);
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

    copiedSheet.conditionalFormats = (copiedSheet.conditionalFormats ?? []).map(
      (rule) => {
        const nextRule: ConditionalFormatRule = {
          ...rule,
          id: this.nextConditionalFormatRuleId(),
          ranges: rule.ranges.map((range) => {
            const nextRange = {
              start: { ...range.start },
              end: { ...range.end },
              ...(range.sheet ? { sheet: range.sheet } : {}),
            };
            rewriteRangeSheetName(nextRange);
            return nextRange;
          }),
          condition: rewriteConditionalFormatConditionFormulas(
            rule.condition,
            rewriteCopiedFormula,
          ),
          ...(rule.scope
            ? {
                scope: {
                  ...rule.scope,
                  pivotTableId: copiedPivotTableIds.get(rule.scope.pivotTableId)
                    ?? rule.scope.pivotTableId,
                },
              }
            : {}),
        };
        return nextRule;
      },
    );

    copiedSheet.dataValidationRules = copiedSheet.dataValidationRules?.map((rule) => {
      const nextRule: DataValidationRule = {
        ...rule,
        id: this.nextDataValidationId(),
        ranges: rule.ranges.map((range) => ({
          start: { ...range.start },
          end: { ...range.end },
        })),
      };
      if (nextRule.condition.kind === "list") {
        const source = nextRule.condition.source;
        if (source.kind === "range" && source.sheetId === sheetId) {
          nextRule.condition = {
            ...nextRule.condition,
            source: {
              ...source,
              sheetId: copiedSheetId,
              range: {
                start: { ...source.range.start },
                end: { ...source.range.end },
              },
            },
          };
        }
      } else if (nextRule.condition.kind === "customFormula") {
        nextRule.condition = {
          ...nextRule.condition,
          formula: rewriteCopiedFormula(nextRule.condition.formula),
        };
      } else if (nextRule.condition.kind === "number") {
        const rewriteOperand = (operand: DataValidationOperand): DataValidationOperand => (
          operand.kind === "formula"
            ? { kind: "formula", formula: rewriteCopiedFormula(operand.formula) }
            : { ...operand }
        );
        nextRule.condition = {
          ...nextRule.condition,
          operand: rewriteOperand(nextRule.condition.operand),
          ...(nextRule.condition.operand2
            ? { operand2: rewriteOperand(nextRule.condition.operand2) }
            : {}),
        };
      }
      return nextRule;
    });

    for (const copiedTableId of copiedTableIds.values()) {
      const copiedTable = snapshot.tables[copiedTableId]!;
      for (const column of copiedTable.columns) {
        if (column.calculatedFormula) {
          column.calculatedFormula = rewriteCopiedFormula(column.calculatedFormula);
        }
        if (column.total?.customFormula) {
          column.total.customFormula = rewriteCopiedFormula(column.total.customFormula);
        }
      }
    }

    const usedPivotNames = new Set(
      Object.values(snapshot.pivotTables ?? {}).map((pivotTable) => (
        pivotTable.name.toUpperCase()
      )),
    );
    for (const sourcePivotTable of Object.values(snapshot.pivotTables ?? {})) {
      const copiedPivotTableId = copiedPivotTableIds.get(sourcePivotTable.id);
      if (!copiedPivotTableId) continue;
      const copiedPivotTableName = nextCopyName(
        sourcePivotTable.name,
        usedPivotNames,
        "_",
      );
      usedPivotNames.add(copiedPivotTableName.toUpperCase());
      const definition = clonePivotDefinition(sourcePivotTable.definition);
      const copiedPivotTable: SpreadsheetPivotTable = {
        ...cloneSpreadsheetPivotTable(sourcePivotTable),
        id: copiedPivotTableId,
        name: copiedPivotTableName,
        sourceId: copiedPivotSourceIds.get(sourcePivotTable.sourceId)
          ?? sourcePivotTable.sourceId,
        sheetId: copiedSheetId,
        definition: clonePivotDefinition({
          ...definition,
          filters: definition.filters.map((filter, index) => ({
            ...filter,
            id: `${copiedPivotTableId}:filter:${index + 1}`,
            ...(filter.kind === "slicerItems"
              ? {
                  slicerId: copiedObjectIds.get(filter.slicerId)
                    ?? filter.slicerId,
                }
              : {}),
          })),
        }),
        resultRevision: 1,
      };
      snapshot.pivotTables![copiedPivotTableId] = copiedPivotTable;
    }

    for (const namedRange of Object.values(snapshot.namedRanges)) {
      const scope = getNamedRangeScope(namedRange);
      if (scope.kind !== "worksheet" || scope.sheetId !== sheetId) continue;

      const copiedScope = { kind: "worksheet" as const, sheetId: copiedSheetId };
      const copiedPivotTableId = namedRange.source
        ? copiedPivotTableIds.get(namedRange.source.pivotTableId)
        : undefined;
      snapshot.namedRanges[getNamedRangeStorageKey(namedRange.name, copiedScope)] = {
        ...namedRange,
        sheetId: namedRange.sheetId === sheetId ? copiedSheetId : namedRange.sheetId,
        ...(namedRange.refersTo
          ? {
              refersTo: renameSheetRefsInFormula(
                namedRange.refersTo,
                sourceSheet.name,
                copiedSheetName,
              ),
            }
          : {}),
        start: { ...namedRange.start },
        end: { ...namedRange.end },
        ...(namedRange.baseCell ? { baseCell: { ...namedRange.baseCell } } : {}),
        scope: copiedScope,
        ...(namedRange.source
          ? {
              source: {
                ...namedRange.source,
                pivotTableId: copiedPivotTableId ?? namedRange.source.pivotTableId,
              },
            }
          : {}),
      };
    }

    const usedObjectNames = new Set(
      Object.values(snapshot.sheetObjects ?? {}).map((object) => (
        object.name.toUpperCase()
      )),
    );
    for (const sourceObject of Object.values(snapshot.sheetObjects ?? {})) {
      const copiedObjectId = copiedObjectIds.get(sourceObject.id);
      if (!copiedObjectId) continue;
      const copiedObjectName = nextCopyName(sourceObject.name, usedObjectNames, " (");
      usedObjectNames.add(copiedObjectName.toUpperCase());
      const copiedObject = cloneSheetObject(sourceObject);
      copiedObject.id = copiedObjectId;
      copiedObject.name = copiedObjectName;
      copiedObject.sheetId = copiedSheetId;
      if (copiedObject.kind === "chart" && copiedObject.chart) {
        copiedObject.chart = remapCopiedChartSpec(
          copiedObject.chart,
          sheetId,
          copiedSheetId,
          copiedTableIds,
          copiedPivotTableIds,
        );
      }
      if (copiedObject.kind === "slicer") {
        copiedObject.slicer = {
          ...copiedObject.slicer,
          sourceId: copiedPivotSourceIds.get(copiedObject.slicer.sourceId)
            ?? copiedObject.slicer.sourceId,
          pivotTableIds: copiedObject.slicer.pivotTableIds.map((pivotTableId) => (
            copiedPivotTableIds.get(pivotTableId) ?? pivotTableId
          )),
        };
      }
      snapshot.sheetObjects![copiedObjectId] = copiedObject;
    }

    snapshot.sheets[copiedSheetId] = copiedSheet;
    snapshot.sheetOrder.splice(insertionIndex, 0, copiedSheetId);
    this.replaceDocument(snapshot);
    return copiedSheetId;
  }

  /**
   * Moves an existing sheet to a zero-based position in the workbook tab order.
   */
  moveSheet(sheetId: string, targetIndex: number): boolean {
    if (!this.state.sheets[sheetId]) return false;
    if (
      !Number.isInteger(targetIndex)
      || targetIndex < 0
      || targetIndex >= this.state.sheetOrder.length
    ) {
      return false;
    }

    const currentIndex = this.state.sheetOrder.indexOf(sheetId);
    if (currentIndex < 0 || currentIndex === targetIndex) return false;

    this.updateDocument((document) => {
      const nextOrder = document.sheetOrder.filter((id) => id !== sheetId);
      nextOrder.splice(targetIndex, 0, sheetId);
      document.sheetOrder = nextOrder;
      this.rebuildFormulaPlan(document);
    }, {
      recalc: false,
      reapplyFilters: false,
      refreshAutomaticPivotSources: false,
    });

    return true;
  }

  /**
   * Returns a worksheet's durable tab visibility. Legacy worksheets are visible.
   */
  getSheetVisibility(sheetId: string): WorksheetVisibility | null {
    const sheet = this.state.sheets[sheetId];
    if (!sheet) return null;
    return sheet.visibility === "hidden" ? "hidden" : "visible";
  }

  /**
   * Changes worksheet tab visibility while preserving at least one visible sheet.
   */
  setSheetVisibility(sheetId: string, visibility: WorksheetVisibility): boolean {
    const sheet = this.state.sheets[sheetId];
    if (!sheet || (visibility !== "visible" && visibility !== "hidden")) return false;
    const currentVisibility = sheet.visibility === "hidden" ? "hidden" : "visible";
    if (currentVisibility === visibility) return false;
    if (
      visibility === "hidden"
      && this.state.sheetOrder.filter(
        (id) => this.state.sheets[id]?.visibility !== "hidden",
      ).length <= 1
    ) {
      return false;
    }

    this.updateDocument((document) => {
      const target = document.sheets[sheetId];
      if (target) target.visibility = visibility;
    }, {
      recalc: false,
      reapplyFilters: false,
      refreshAutomaticPivotSources: false,
    });
    return true;
  }

  /**
   * Returns whether interactive gridlines are visible for a worksheet.
   * Legacy worksheets without explicit metadata show gridlines.
   */
  getSheetGridlinesVisibility(sheetId: string): boolean | null {
    const sheet = this.state.sheets[sheetId];
    if (!sheet) return null;
    return sheet.showGridlines !== false;
  }

  /**
   * Changes interactive worksheet gridline visibility without affecting print settings.
   */
  setSheetGridlinesVisibility(sheetId: string, showGridlines: boolean): boolean {
    const sheet = this.state.sheets[sheetId];
    if (!sheet || typeof showGridlines !== "boolean") return false;
    if ((sheet.showGridlines !== false) === showGridlines) return false;

    this.updateDocument((document) => {
      const target = document.sheets[sheetId];
      if (target) target.showGridlines = showGridlines;
    }, {
      recalc: false,
      reapplyFilters: false,
      refreshAutomaticPivotSources: false,
    });
    return true;
  }

  /**
   * Returns a worksheet's normalized durable tab color, if one is set.
   */
  getSheetTabColor(sheetId: string): string | null | undefined {
    const sheet = this.state.sheets[sheetId];
    if (!sheet) return null;
    return normalizeDocumentColor(sheet.tabColor);
  }

  /**
   * Sets or clears a worksheet tab color without affecting calculation state.
   */
  setSheetTabColor(sheetId: string, color?: string): boolean {
    const sheet = this.state.sheets[sheetId];
    if (!sheet) return false;
    const nextColor = color === undefined ? undefined : normalizeDocumentColor(color);
    if (color !== undefined && !nextColor) return false;
    const currentColor = normalizeDocumentColor(sheet.tabColor);
    if (currentColor === nextColor) return false;

    this.updateDocument((document) => {
      const target = document.sheets[sheetId];
      if (!target) return;
      if (nextColor) target.tabColor = nextColor;
      else delete target.tabColor;
    }, {
      recalc: false,
      reapplyFilters: false,
      refreshAutomaticPivotSources: false,
    });
    return true;
  }

  /**
   * Removes a sheet when at least one sheet remains in the document.
   */
  removeSheet(sheetId: string): boolean {
    if (this.state.sheetOrder.length <= 1) return false;
    const sheet = this.state.sheets[sheetId];
    if (!sheet) return false;
    if (
      sheet.visibility !== "hidden"
      && this.state.sheetOrder.filter(
        (id) => this.state.sheets[id]?.visibility !== "hidden",
      ).length <= 1
    ) {
      return false;
    }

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

    const removedSlicers = Object.values(this.state.sheetObjects).filter(
      (object): object is Extract<SheetObject, { kind: "slicer" }> => (
        object.kind === "slicer" && object.sheetId === sheetId
      ),
    );
    for (const slicer of removedSlicers) {
      for (const pivotTableId of slicer.slicer.pivotTableIds) {
        if (removedPivotTableIds.has(pivotTableId)) continue;
        const pivotTable = this.state.pivotTables[pivotTableId];
        if (!pivotTable) continue;
        const nextDefinition: PivotDefinition = {
          ...pivotTable.definition,
          filters: pivotTable.definition.filters.filter((filter) => (
            filter.kind !== "slicerItems" || filter.slicerId !== slicer.id
          )),
        };
        if (!this.pivotOrchestrator.updateDefinition(
          pivotTable.id,
          nextDefinition,
        ).ok) {
          return false;
        }
      }
    }

    this.updateDocument((document) => {
      const fallbackNameBaseSheetId = document.sheetOrder.find((id) => id !== sheetId);
      const invalidateRemovedSheetReference = (formula: string) => (
        invalidateSheetRefsInFormula(formula, sheet.name, {
          locale: this.locale,
          decimalSeparator: this.decimalSeparator,
        })
      );
      delete document.sheets[sheetId];
      document.namedRanges = Object.fromEntries(
        Object.entries(document.namedRanges).flatMap(([key, namedRange]) => {
          const scope = getNamedRangeScope(namedRange);
          if (scope.kind === "worksheet" && scope.sheetId === sheetId) return [];
          const refersTo = namedRange.refersTo
            ? invalidateRemovedSheetReference(namedRange.refersTo)
            : undefined;
          if (
            namedRange.refersTo
            && namedRange.sheetId === sheetId
            && fallbackNameBaseSheetId
          ) {
            return [[key, {
              ...namedRange,
              ...(refersTo ? { refersTo } : {}),
              sheetId: fallbackNameBaseSheetId,
              start: { ...namedRange.start },
              end: { ...namedRange.end },
              ...(namedRange.baseCell ? { baseCell: { ...namedRange.baseCell } } : {}),
            }]];
          }
          return [[key, namedRange.sheetId === sheetId
            ? {
                ...namedRange,
                ...(refersTo ? { refersTo } : {}),
                start: { ...namedRange.start },
                end: { ...namedRange.end },
                referenceError: ErrorType.REF,
              }
            : refersTo && refersTo !== namedRange.refersTo
              ? { ...namedRange, refersTo }
              : namedRange]];
        }),
      );
      document.sheetOrder = document.sheetOrder.filter((id) => id !== sheetId);
      for (const worksheet of Object.values(document.sheets)) {
        for (const cell of Object.values(worksheet.cells)) {
          const nextInput = invalidateRemovedSheetReference(cell.input);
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
        for (const rule of worksheet.dataValidationRules ?? []) {
          if (rule.condition.kind === "customFormula") {
            rule.condition.formula = invalidateRemovedSheetReference(
              rule.condition.formula,
            );
          } else if (rule.condition.kind === "number") {
            rule.condition.operand = rewriteFormulaOperand(
              rule.condition.operand,
              invalidateRemovedSheetReference,
            );
            if (rule.condition.operand2) {
              rule.condition.operand2 = rewriteFormulaOperand(
                rule.condition.operand2,
                invalidateRemovedSheetReference,
              );
            }
          }
        }
        if (worksheet.conditionalFormats) {
          worksheet.conditionalFormats = worksheet.conditionalFormats.map((rule) => ({
            ...rule,
            condition: rewriteConditionalFormatConditionFormulas(
              rule.condition,
              invalidateRemovedSheetReference,
            ),
          }));
        }
      }
      for (const table of Object.values(document.tables)) {
        if (table.sheetId === sheetId) continue;
        for (const column of table.columns) {
          if (column.calculatedFormula) {
            column.calculatedFormula = invalidateRemovedSheetReference(
              column.calculatedFormula,
            );
          }
          if (column.total?.customFormula) {
            column.total = {
              ...column.total,
              customFormula: invalidateRemovedSheetReference(
                column.total.customFormula,
              ),
            };
          }
        }
      }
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
      this.pivotOrchestrator.removeRuntimeResultStates(removedPivotTableIds);
      document.sheetObjects = Object.fromEntries(
        Object.entries(document.sheetObjects)
          .filter(([, object]) => object.sheetId !== sheetId)
          .filter(([, object]) => !(
            object.kind === "chart"
            && object.chart?.pivotChart
            && object.chart.source?.kind === "pivotTableResult"
            && removedPivotTableIds.has(object.chart.source.pivotTableId)
          ))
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
              const namedRangeSource = source?.kind === "namedRange"
                ? resolveNamedRange(
                    document.namedRanges,
                    source.name,
                    nextObject.sheetId,
                  )
                : undefined;
              const sourceWasRemoved = source?.kind === "range"
                ? source.sheetId === sheetId
                : source?.kind === "table"
                  ? removedTableIds.has(source.tableId)
                  : source?.kind === "namedRange"
                    ? !namedRangeSource || Boolean(namedRangeSource.referenceError)
                    : source?.kind === "pivotTableResult"
                      ? removedPivotTableIds.has(source.pivotTableId)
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
      for (const [objectId, object] of Object.entries(document.sheetObjects)) {
        if (object.kind !== "slicer") continue;
        const pivotTableIds = object.slicer.pivotTableIds.filter(
          (pivotTableId) => !removedPivotTableIds.has(pivotTableId),
        );
        if (pivotTableIds.length === object.slicer.pivotTableIds.length) continue;
        if (pivotTableIds.length === 0) {
          delete document.sheetObjects[objectId];
          continue;
        }
        object.slicer = {
          ...object.slicer,
          pivotTableIds,
        };
      }
      this.rebuildFormulaPlan(document);
    }, { invalidateAllPivotSources: true });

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
    const nextKey = normalizeNamedRangeKey(nextName);
    if (
      this.workbookName
      && nextKey === normalizeNamedRangeKey(this.workbookName)
    ) {
      return false;
    }
    if (
      Object.values(this.state.sheets).some(
        (other) => (
          other.id !== sheetId
          && normalizeNamedRangeKey(other.name) === nextKey
        ),
      )
    ) {
      return false;
    }

    this.updateDocument((document) => {
      const targetSheet = document.sheets[sheetId];
      if (!targetSheet) return;

      const previousName = targetSheet.name;
      targetSheet.name = nextName;

      for (const namedRange of Object.values(document.namedRanges)) {
        if (!namedRange.refersTo) continue;
        namedRange.refersTo = renameSheetRefsInFormula(
          namedRange.refersTo,
          previousName,
          nextName,
        );
      }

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
        for (const rule of worksheet.dataValidationRules ?? []) {
          if (rule.condition.kind === "customFormula") {
            rule.condition.formula = renameSheetRefsInFormula(
              rule.condition.formula,
              previousName,
              nextName,
            );
            continue;
          }
          if (rule.condition.kind !== "number") continue;
          rule.condition.operand = rule.condition.operand.kind === "formula"
            ? {
                kind: "formula",
                formula: renameSheetRefsInFormula(
                  rule.condition.operand.formula,
                  previousName,
                  nextName,
                ),
              }
            : rule.condition.operand;
          if (rule.condition.operand2?.kind === "formula") {
            rule.condition.operand2 = {
              kind: "formula",
              formula: renameSheetRefsInFormula(
                rule.condition.operand2.formula,
                previousName,
                nextName,
              ),
            };
          }
        }
      }

      this.rebuildFormulaPlan(document);
    }, { invalidateAllPivotSources: true });

    return true;
  }

  defineNamedRange(name: string, input: NamedRangeInput): boolean {
    if (!isValidNamedRangeName(name) || (input.comment?.length ?? 0) > 255) return false;

    const scope = input.scope?.kind === "worksheet"
      ? { kind: "worksheet" as const, sheetId: input.scope.sheetId }
      : { kind: "workbook" as const };
    if (scope.kind === "worksheet" && !this.state.sheets[scope.sheetId]) return false;
    if (Object.values(this.state.tables).some(
      (table) => normalizeNamedRangeKey(table.name) === normalizeNamedRangeKey(name),
    )) return false;

    const pivotResultState = input.source
      ? this.pivotOrchestrator.getResultState(input.source.pivotTableId)
      : undefined;
    if (input.source && !pivotResultState?.region) return false;
    const target = pivotResultState?.region
      ? {
          sheetId: pivotResultState.region.sheetId,
          start: pivotResultState.region.range.start,
          end: pivotResultState.region.range.end,
        }
      : input;
    const sheet = this.state.sheets[target.sheetId];
    if (!sheet) return false;

    const key = getNamedRangeStorageKey(name, scope);
    const start = this.resolveSheetCoord(sheet, target.start);
    const end = this.resolveSheetCoord(sheet, target.end ?? target.start);
    const normalized = createNamedRange(name, {
      sheetId: target.sheetId,
      start,
      end,
      ...(input.scope ? { scope } : {}),
      ...(input.source ? { source: input.source } : {}),
      ...(input.comment ? { comment: input.comment } : {}),
    });
    const previous = this.state.namedRanges[key];
    const previousScope = previous ? getNamedRangeScope(previous) : undefined;
    const normalizedScope = getNamedRangeScope(normalized);
    if (
      previous
      && previous.name === normalized.name
      && previous.sheetId === normalized.sheetId
      && previous.start.row === normalized.start.row
      && previous.start.col === normalized.start.col
      && previous.end.row === normalized.end.row
      && previous.end.col === normalized.end.col
      && previousScope?.kind === normalizedScope.kind
      && (
        normalizedScope.kind === "workbook"
        || previousScope?.kind === "worksheet"
        && previousScope.sheetId === normalizedScope.sheetId
      )
      && previous.source?.kind === normalized.source?.kind
      && previous.source?.pivotTableId === normalized.source?.pivotTableId
      && previous.refersTo === undefined
      && previous.referenceError === undefined
      && previous.comment === normalized.comment
    ) {
      return false;
    }

    this.updateDocument((document) => {
      document.namedRanges[key] = normalized;
    }, { formulaPlan: "rebuild", invalidateAllPivotSources: true });

    return true;
  }

  defineNamedFormula(name: string, input: DefinedNameFormulaInput): boolean {
    if (!isValidNamedRangeName(name)) return false;
    const scope = input.scope?.kind === "worksheet"
      ? { kind: "worksheet" as const, sheetId: input.scope.sheetId }
      : { kind: "workbook" as const };
    if (scope.kind === "worksheet" && !this.state.sheets[scope.sheetId]) return false;
    const baseSheet = this.state.sheets[input.baseSheetId];
    if (!baseSheet || (input.comment?.length ?? 0) > 255) return false;
    if (Object.values(this.state.tables).some(
      (table) => normalizeNamedRangeKey(table.name) === normalizeNamedRangeKey(name),
    )) return false;

    let refersTo: string;
    try {
      const raw = input.refersTo.trim();
      const formula = raw.startsWith("=") ? raw : `=${raw}`;
      refersTo = canonicalizeFormulaInput(formula, {
        locale: this.locale,
        functionLanguage: this.functionLanguage,
        decimalSeparator: this.decimalSeparator,
        functionRegistry: this.formulaFunctionRegistry,
      });
      const expression = getFormulaExpression(refersTo);
      if (expression === null) return false;
      parseFormula(tokenizeFormula(expression), {
        functionRegistry: this.formulaFunctionRegistry,
      });
    } catch {
      return false;
    }

    const baseCell = this.resolveSheetCoord(
      baseSheet,
      input.baseCell ?? { row: 0, col: 0 },
    );
    const normalized: NamedRange = {
      ...createNamedRange(name, {
        sheetId: baseSheet.id,
        start: baseCell,
        scope,
      }),
      refersTo,
      baseCell: { ...baseCell },
      ...(input.comment?.trim() ? { comment: input.comment.trim() } : {}),
    };
    const key = getNamedRangeStorageKey(name, scope);
    const previous = this.state.namedRanges[key];
    if (
      previous
      && previous.name === normalized.name
      && previous.refersTo === normalized.refersTo
      && previous.sheetId === normalized.sheetId
      && previous.baseCell?.row === normalized.baseCell?.row
      && previous.baseCell?.col === normalized.baseCell?.col
      && previous.comment === normalized.comment
    ) return false;

    this.updateDocument((document) => {
      document.namedRanges[key] = normalized;
    }, { formulaPlan: "rebuild", invalidateAllPivotSources: true });
    return true;
  }

  removeNamedRange(name: string, scope: NamedRangeScope = { kind: "workbook" }): boolean {
    const key = getNamedRangeStorageKey(name, scope);
    if (!this.state.namedRanges[key]) return false;

    this.updateDocument((document) => {
      delete document.namedRanges[key];
    }, { formulaPlan: "rebuild", invalidateAllPivotSources: true });

    return true;
  }

  renameNamedRange(
    name: string,
    nextName: string,
    scope: NamedRangeScope = { kind: "workbook" },
  ): boolean {
    const currentKey = getNamedRangeStorageKey(name, scope);
    const nextKey = getNamedRangeStorageKey(nextName, scope);
    const current = this.state.namedRanges[currentKey];
    if (!current || !isValidNamedRangeName(nextName)) return false;
    if (currentKey !== nextKey && this.state.namedRanges[nextKey]) return false;
    if (Object.values(this.state.tables).some(
      (table) => normalizeNamedRangeKey(table.name) === normalizeNamedRangeKey(nextName),
    )) return false;
    if (current.name === nextName.trim()) return false;

    this.updateDocument((document) => {
      const currentScope = getNamedRangeScope(current);
      const referenceResolvesToCurrent = (
        hostSheetId: string,
        qualifier?: string,
      ): boolean => {
        if (!qualifier) {
          if (currentScope.kind === "worksheet") {
            return currentScope.sheetId === hostSheetId;
          }
          return !document.namedRanges[getNamedRangeStorageKey(current.name, {
            kind: "worksheet",
            sheetId: hostSheetId,
          })];
        }

        const qualifierKey = normalizeNamedRangeKey(qualifier);
        const qualifiedSheet = Object.values(document.sheets).find(
          (sheet) => normalizeNamedRangeKey(sheet.name) === qualifierKey,
        );
        if (qualifiedSheet) {
          return currentScope.kind === "worksheet"
            && currentScope.sheetId === qualifiedSheet.id;
        }
        return currentScope.kind === "workbook"
          && Boolean(this.workbookName)
          && normalizeNamedRangeKey(this.workbookName!) === qualifierKey;
      };
      const rewriteForHost = (formula: string, hostSheetId: string) => (
        renameNamedRangeRefsInFormula(
          formula,
          current.name,
          nextName.trim(),
          {
            locale: this.locale,
            decimalSeparator: this.decimalSeparator,
            functionRegistry: this.formulaFunctionRegistry,
            shouldRename: ({ qualifier }) => (
              referenceResolvesToCurrent(hostSheetId, qualifier)
            ),
          },
        )
      );
      const renamed = {
        ...current,
        name: nextName.trim(),
        start: { ...current.start },
        end: { ...current.end },
        ...(current.source ? { source: { ...current.source } } : {}),
      };
      delete document.namedRanges[currentKey];
      document.namedRanges[nextKey] = renamed;
      for (const sheet of Object.values(document.sheets)) {
        for (const rule of sheet.dataValidationRules ?? []) {
          if (rule.condition.kind === "list") {
            const source = rule.condition.source;
            if (
              source.kind === "namedRange"
              && normalizeNamedRangeKey(source.name) === normalizeNamedRangeKey(current.name)
              && referenceResolvesToCurrent(sheet.id)
            ) {
              source.name = renamed.name;
            }
          } else if (rule.condition.kind === "number") {
            rule.condition.operand = renameNamedRangeFormulaOperand(
              rule.condition.operand,
              (formula) => rewriteForHost(formula, sheet.id),
            );
            if (rule.condition.operand2) {
              rule.condition.operand2 = renameNamedRangeFormulaOperand(
                rule.condition.operand2,
                (formula) => rewriteForHost(formula, sheet.id),
              );
            }
          } else if (rule.condition.kind === "customFormula") {
            rule.condition.formula = rewriteForHost(
              rule.condition.formula,
              sheet.id,
            );
          }
        }

        for (const cell of Object.values(sheet.cells)) {
          if (
            cell.hyperlink?.kind === "namedRange"
            && normalizeNamedRangeKey(cell.hyperlink.name)
              === normalizeNamedRangeKey(current.name)
            && referenceResolvesToCurrent(sheet.id)
          ) {
            cell.hyperlink = { ...cell.hyperlink, name: renamed.name };
          }
          const nextInput = rewriteForHost(
            cell.input,
            sheet.id,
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

        if (sheet.conditionalFormats) {
          sheet.conditionalFormats = sheet.conditionalFormats.map((rule) => ({
            ...rule,
            condition: renameNamedRangeInConditionalFormatCondition(
              rule.condition,
              (formula) => rewriteForHost(formula, sheet.id),
            ),
          }));
        }
      }

      for (const table of Object.values(document.tables)) {
        for (const column of table.columns) {
          if (column.calculatedFormula) {
            column.calculatedFormula = rewriteForHost(
              column.calculatedFormula,
              table.sheetId,
            );
          }
          if (column.total?.customFormula) {
            column.total = {
              ...column.total,
              customFormula: rewriteForHost(
                column.total.customFormula,
                table.sheetId,
              ),
            };
          }
        }
      }

      for (const definedName of Object.values(document.namedRanges)) {
        if (!definedName.refersTo || definedName === renamed) continue;
        const definedScope = getNamedRangeScope(definedName);
        const evaluationSheetId = definedScope.kind === "worksheet"
          ? definedScope.sheetId
          : definedName.sheetId;
        definedName.refersTo = rewriteForHost(
          definedName.refersTo,
          evaluationSheetId,
        );
      }

      for (const object of Object.values(document.sheetObjects)) {
        if (object.kind !== "chart" || !object.chart?.source) continue;
        const source = object.chart.source;
        if (
          source.kind === "namedRange"
          && normalizeNamedRangeKey(source.name) === normalizeNamedRangeKey(current.name)
          && referenceResolvesToCurrent(object.sheetId)
        ) {
          object.chart = {
            ...object.chart,
            source: { ...source, name: renamed.name },
          };
        }
      }
    }, { formulaPlan: "rebuild", invalidateAllPivotSources: true });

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
    }, {
      formulaPlan: "rebuild",
      reapplyFilters: false,
      dirtyPivotSourceRanges: [{ sheetId: table.sheetId, range: table.range }],
    });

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
    }, {
      formulaPlan: "rebuild",
      reapplyFilters: false,
      dirtyPivotSourceTableIds: [table.id],
      dirtyPivotSourceRanges: [
        { sheetId: table.sheetId, range: table.range },
        { sheetId: table.sheetId, range },
      ],
    });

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
    }, {
      formulaPlan: "rebuild",
      reapplyFilters: false,
      dirtyPivotSourceTableIds: [table.id],
      dirtyPivotSourceRanges: [
        { sheetId: table.sheetId, range: table.range },
        { sheetId: table.sheetId, range: nextTable.range },
      ],
    });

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
    }, {
      recalc: !!table.showTotals,
      reapplyFilters: false,
      dirtyPivotSourceTableIds: [table.id],
      dirtyPivotSourceRanges: [{ sheetId: table.sheetId, range: table.range }],
    });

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
        this.rewriteDataValidationFormulaConditions(
          worksheet,
          (formula) => renameTableRefsInFormula(
            formula,
            previousName,
            nextName,
          ),
        );
      }

      this.rebuildFormulaPlan(document);
    }, {
      formulaPlan: "preserve",
      reapplyFilters: false,
      invalidateAllPivotSources: true,
    });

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
    }, {
      formulaPlan: "rebuild",
      reapplyFilters: false,
      dirtyPivotSourceTableIds: [table.id],
      dirtyPivotSourceRanges: [{ sheetId: table.sheetId, range: table.range }],
    });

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

  canTrimWhitespaceInRanges(
    sheetId: string,
    ranges: readonly SelectionRange[],
  ): boolean {
    return this.normalizeTrimWhitespaceRanges(sheetId, ranges) !== null;
  }

  trimWhitespaceInRanges(
    sheetId: string,
    ranges: readonly SelectionRange[],
  ): SpreadsheetTrimWhitespaceResult | null {
    const normalizedRanges = this.normalizeTrimWhitespaceRanges(sheetId, ranges);
    const sheet = this.state.sheets[sheetId];
    if (!normalizedRanges || !sheet) return null;

    const writes: CellWrite[] = [];
    let scannedCellCount = 0;
    for (const range of normalizedRanges) {
      const bounds = normalizeBounds(range);
      for (let row = bounds.topLeft.row; row <= bounds.bottomRight.row; row += 1) {
        for (let col = bounds.topLeft.col; col <= bounds.bottomRight.col; col += 1) {
          scannedCellCount += 1;
          const cell = sheet.cells[cellKey(row, col)];
          if (!this.isDurableLiteralTextCell(cell)) continue;

          const normalizedText = this.trimOrdinarySpaces(cell.value);
          if (normalizedText === cell.value) continue;
          writes.push(normalizedText === ""
            ? { kind: "clear-input", sheetId, row, col }
            : {
                kind: "literal-value",
                sheetId,
                row,
                col,
                input: normalizedText,
                value: normalizedText,
                source: { kind: "text" },
                ...(cell.format ? { format: cell.format } : {}),
              });
        }
      }
    }

    const result = this.writeCells(writes);
    return {
      ...result,
      changedCellCount: result.ok ? writes.length : 0,
      scannedCellCount,
    };
  }

  canRemoveDuplicatesFromRange(
    sheetId: string,
    range: SelectionRange,
    columnIndexes: readonly number[],
    options: SpreadsheetRangeRemoveDuplicatesOptions = {},
  ): boolean {
    const sheet = this.state.sheets[sheetId];
    if (!sheet) return false;

    const bounds = normalizeBounds(range);
    const width = bounds.bottomRight.col - bounds.topLeft.col + 1;
    const height = bounds.bottomRight.row - bounds.topLeft.row + 1;
    const duplicateColumnIndexes = this.normalizeRangeDuplicateColumnIndexes(
      bounds,
      columnIndexes,
    );
    const hasHeaders = options.hasHeaders ?? false;
    const dataStartRow = bounds.topLeft.row + (hasHeaders ? 1 : 0);

    return bounds.topLeft.row >= 0
      && bounds.topLeft.col >= 0
      && bounds.bottomRight.row < this.state.config.rows
      && bounds.bottomRight.col < this.state.config.cols
      && width * height <= 100_000
      && duplicateColumnIndexes.length > 0
      && dataStartRow <= bounds.bottomRight.row
      && !this.hasPivotGeneratedRegionIntersection(sheetId, bounds)
      && !this.hasMergeInRange(sheetId, bounds)
      && !this.hasSpillInRange(sheet, bounds)
      && !Object.values(this.state.tables).some((table) => (
        table.sheetId === sheetId
        && doBoundsIntersect(bounds, getSpreadsheetTableBounds(table))
      ));
  }

  removeDuplicatesFromRange(
    sheetId: string,
    range: SelectionRange,
    columnIndexes: readonly number[],
    options: SpreadsheetRangeRemoveDuplicatesOptions = {},
  ): SpreadsheetRangeRemoveDuplicatesResult | null {
    if (!this.canRemoveDuplicatesFromRange(sheetId, range, columnIndexes, options)) {
      return null;
    }

    const sheet = this.state.sheets[sheetId];
    if (!sheet) return null;

    const bounds = normalizeBounds(range);
    const duplicateColumnIndexes = this.normalizeRangeDuplicateColumnIndexes(
      bounds,
      columnIndexes,
    );
    const hasHeaders = options.hasHeaders ?? false;
    const dataStartRow = bounds.topLeft.row + (hasHeaders ? 1 : 0);
    const rowPlan = this.getRangeRemoveDuplicatesRowPlan(
      sheet,
      bounds,
      dataStartRow,
      duplicateColumnIndexes,
    );
    const resultBounds = {
      topLeft: { ...bounds.topLeft },
      bottomRight: {
        row: Math.max(bounds.topLeft.row, dataStartRow + rowPlan.keepRows.length - 1),
        col: bounds.bottomRight.col,
      },
    };

    if (rowPlan.duplicateRows.length > 0) {
      this.updateDocument((document) => {
        this.applyRangeRemoveDuplicatesRows(
          document,
          sheetId,
          bounds,
          dataStartRow,
          rowPlan.keepRows,
        );
        this.rebuildFormulaPlan(document);
      }, {
        invalidateAllPivotSources: true,
      });
    }

    return {
      range: boundsToCellRange(resultBounds),
      removedRowCount: rowPlan.duplicateRows.length,
      uniqueRowCount: rowPlan.keepRows.length,
    };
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
    }, { formulaPlan: "rebuild", invalidateAllPivotSources: true });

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

  addPivotSource(
    source: PivotSource,
    resolvedSource?: ResolvedPivotSource,
  ): PivotSource | null {
    return this.pivotOrchestrator.addSource(source, resolvedSource);
  }

  getPivotSource(sourceId: PivotSourceId): PivotSource | undefined {
    return this.pivotOrchestrator.getSource(sourceId);
  }

  getPivotSources(): Record<PivotSourceId, PivotSource> {
    return this.pivotOrchestrator.getSources();
  }

  getCachedResolvedPivotSource(
    sourceId: PivotSourceId,
  ): ResolvedPivotSource | undefined {
    return this.pivotOrchestrator.getCachedResolvedSource(sourceId);
  }

  updatePivotSource(source: PivotSource): PivotSourceUpdateResult {
    return this.pivotOrchestrator.updateSource(source);
  }

  setPivotSourceRefreshPolicy(
    sourceId: PivotSourceId,
    refreshPolicy: PivotRefreshPolicy,
  ): PivotSource | null {
    const updated = this.pivotOrchestrator.setSourceRefreshPolicy(
      sourceId,
      refreshPolicy,
    );
    if (updated && refreshPolicy === "onSourceChange") {
      const dirtiness: PivotSourceDirtiness = updated.kind === "range"
        ? {
            ranges: [{
              sheetId: updated.sheetId,
              range: updated.range,
            }],
          }
        : { tableIds: new Set([updated.tableId]) };
      this.pivotOrchestrator.scheduleAutomaticSourcesRefresh(
        dirtiness,
        this.pivotComputationExecutor,
      );
    }
    return updated;
  }

  removePivotSource(sourceId: PivotSourceId): boolean {
    return this.pivotOrchestrator.removeSource(sourceId);
  }

  createPivotTable(input: CreatePivotTableInput): PivotTableRefreshResult {
    return this.pivotOrchestrator.create(input);
  }

  getPivotTable(pivotTableIdOrName: string): SpreadsheetPivotTable | undefined {
    return this.pivotOrchestrator.get(pivotTableIdOrName);
  }

  getPivotTables(): Record<PivotTableId, SpreadsheetPivotTable> {
    return this.pivotOrchestrator.getAll();
  }

  getPivotTableResultState(
    pivotTableIdOrName: string,
  ): PivotTableResultState | undefined {
    return this.pivotOrchestrator.getResultState(pivotTableIdOrName);
  }

  isPivotTableComputing(pivotTableIdOrName: string): boolean {
    const pivotTable = this.pivotOrchestrator.get(pivotTableIdOrName);
    return pivotTable
      ? (this.pivotComputationTasks.get(pivotTable.id)?.size ?? 0) > 0
      : false;
  }

  cancelPivotTableComputation(pivotTableIdOrName: string): boolean {
    const pivotTable = this.pivotOrchestrator.get(pivotTableIdOrName);
    if (!pivotTable) return false;
    const tasks = this.pivotComputationTasks.get(pivotTable.id);
    if (!tasks || tasks.size === 0) return false;
    for (const task of [...tasks]) task.cancel();
    return true;
  }

  getPivotTableResultWindow(
    pivotTableIdOrName: string,
    query?: PivotTableResultWindowQuery,
  ): PivotTableResultWindow | undefined {
    return this.pivotOrchestrator.getResultWindow(pivotTableIdOrName, query);
  }

  getPivotTableData(
    pivotTableIdOrName: string,
    query: PivotDataQuery,
  ): PivotDataQueryResult {
    return this.pivotOrchestrator.getData(pivotTableIdOrName, query);
  }

  getPivotTableDataAtCell(
    sheetId: string,
    row: number,
    col: number,
    query: PivotDataQuery,
  ): PivotDataQueryResult {
    return this.pivotOrchestrator.getDataAtCell(sheetId, row, col, query);
  }

  getPivotTableDetailsAtCell(
    sheetId: string,
    row: number,
    col: number,
  ): PivotDrillThroughResult {
    return this.pivotOrchestrator.getDetailsAtCell(sheetId, row, col);
  }

  canShowPivotTableDetailsAtCell(
    sheetId: string,
    row: number,
    col: number,
  ): boolean {
    return this.pivotOrchestrator.canShowDetailsAtCell(sheetId, row, col);
  }

  getPivotGeneratedCell(
    sheetId: string,
    row: number,
    col: number,
  ): PivotGeneratedCellMatch | null {
    return this.pivotOrchestrator.findGeneratedCell(sheetId, row, col);
  }

  getConditionalFormatPivotScopeAtCell(
    sheetId: string,
    row: number,
    col: number,
  ): ConditionalFormatPivotScope | null {
    return this.pivotOrchestrator.getConditionalFormatScopeAtCell(
      sheetId,
      row,
      col,
    );
  }

  refreshPivotTable(pivotTableIdOrName: string): PivotTableRefreshResult {
    return this.pivotOrchestrator.refresh(pivotTableIdOrName);
  }

  refreshAllPivotTables(): PivotTableRefreshAllResult {
    return this.pivotOrchestrator.refreshAll();
  }

  refreshAllPivotTablesAsync(): PivotTableRefreshAllTask {
    return this.pivotOrchestrator.refreshAllAsync(
      this.pivotComputationExecutor,
    );
  }

  refreshPivotTableAsync(
    pivotTableIdOrName: string,
  ): PivotTableRefreshTask {
    return this.pivotOrchestrator.refreshAsync(
      pivotTableIdOrName,
      this.pivotComputationExecutor,
    );
  }

  updatePivotTableDefinition(
    pivotTableIdOrName: string,
    definition: PivotDefinition,
  ): PivotTableRefreshResult {
    const pivotTable = this.pivotOrchestrator.get(pivotTableIdOrName);
    if (!pivotTable) {
      return this.pivotOrchestrator.updateDefinition(
        pivotTableIdOrName,
        definition,
      );
    }
    return this.pivotOrchestrator.updateDefinition(
      pivotTable.id,
      this.withConnectedPivotSlicerFilters(pivotTable, definition),
    );
  }

  updatePivotTableDefinitionAsync(
    pivotTableIdOrName: string,
    definition: PivotDefinition,
  ): PivotTableRefreshTask {
    const pivotTable = this.pivotOrchestrator.get(pivotTableIdOrName);
    return this.pivotOrchestrator.updateDefinitionAsync(
      pivotTable?.id ?? pivotTableIdOrName,
      pivotTable
        ? this.withConnectedPivotSlicerFilters(pivotTable, definition)
        : definition,
      this.pivotComputationExecutor,
    );
  }

  private registerPivotComputationTask(
    pivotTableIds: readonly PivotTableId[],
    task: PivotComputationTaskHandle,
  ): void {
    const ids = [...new Set(pivotTableIds)];
    if (ids.length === 0) return;
    for (const pivotTableId of ids) {
      const tasks = this.pivotComputationTasks.get(pivotTableId) ?? new Set();
      tasks.add(task);
      this.pivotComputationTasks.set(pivotTableId, tasks);
    }
    this.notify();

    const unregister = (): void => {
      let changed = false;
      for (const pivotTableId of ids) {
        const tasks = this.pivotComputationTasks.get(pivotTableId);
        if (!tasks?.delete(task)) continue;
        changed = true;
        if (tasks.size === 0) this.pivotComputationTasks.delete(pivotTableId);
      }
      if (changed) this.notify();
    };
    void task.result.then(unregister, unregister);
  }

  movePivotTable(
    pivotTableIdOrName: string,
    destination: PivotTableDestination,
  ): PivotTableRefreshResult {
    return this.pivotOrchestrator.move(pivotTableIdOrName, destination);
  }

  duplicatePivotTable(
    pivotTableIdOrName: string,
    destination: PivotTableDestination,
  ): PivotTableRefreshResult {
    return this.pivotOrchestrator.duplicate(pivotTableIdOrName, destination);
  }

  renamePivotTable(pivotTableIdOrName: string, name: string): boolean {
    return this.pivotOrchestrator.rename(pivotTableIdOrName, name);
  }

  removePivotTable(pivotTableIdOrName: string): boolean {
    return this.pivotOrchestrator.remove(pivotTableIdOrName);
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

  getOutlineGroups(
    sheetId: string,
    axis: WorksheetOutlineAxis,
  ): WorksheetOutlineGroup[] {
    return cloneWorksheetOutlineGroups(
      getWorksheetOutlineGroups(this.state.sheets[sheetId], axis),
    );
  }

  canGroupRows(sheetId: string, startRow: number, count: number = 1): boolean {
    return this.canGroupOutline(sheetId, "row", startRow, count);
  }

  canGroupColumns(sheetId: string, startCol: number, count: number = 1): boolean {
    return this.canGroupOutline(sheetId, "column", startCol, count);
  }

  groupRows(sheetId: string, startRow: number, count: number = 1): boolean {
    return this.groupOutline(sheetId, "row", startRow, count);
  }

  groupColumns(sheetId: string, startCol: number, count: number = 1): boolean {
    return this.groupOutline(sheetId, "column", startCol, count);
  }

  canUngroupRows(sheetId: string, startRow: number, count: number = 1): boolean {
    return this.canUngroupOutline(sheetId, "row", startRow, count);
  }

  canUngroupColumns(sheetId: string, startCol: number, count: number = 1): boolean {
    return this.canUngroupOutline(sheetId, "column", startCol, count);
  }

  ungroupRows(sheetId: string, startRow: number, count: number = 1): boolean {
    return this.ungroupOutline(sheetId, "row", startRow, count);
  }

  ungroupColumns(sheetId: string, startCol: number, count: number = 1): boolean {
    return this.ungroupOutline(sheetId, "column", startCol, count);
  }

  setOutlineGroupCollapsed(
    sheetId: string,
    axis: WorksheetOutlineAxis,
    groupId: string,
    collapsed: boolean,
  ): boolean {
    const sheet = this.state.sheets[sheetId];
    const groups = getWorksheetOutlineGroups(sheet, axis);
    const target = groups.find((group) => group.id === groupId);
    if (!sheet || !target || target.collapsed === collapsed) return false;

    const nextGroups = groups.map((group) => (
      group.id === groupId ? { ...group, collapsed } : { ...group }
    ));
    if (collapsed) {
      const candidate = axis === "row"
        ? { ...sheet, rowGroups: nextGroups }
        : { ...sheet, columnGroups: nextGroups };
      const hidden = axis === "row"
        ? getWorksheetEffectiveHiddenRows(candidate)
        : getWorksheetEffectiveHiddenColumns(candidate);
      const limit = this.getOutlineAxisLimit(sheet, axis);
      let visible = 0;
      for (let index = 0; index < limit; index += 1) {
        if (!hidden[index]) visible += 1;
      }
      if (visible === 0) return false;
    }

    this.updateDocument((document) => {
      const targetSheet = document.sheets[sheetId];
      if (!targetSheet) return;
      if (axis === "row") targetSheet.rowGroups = nextGroups;
      else targetSheet.columnGroups = nextGroups;
    }, { recalc: axis === "row" });
    return true;
  }

  setOutlineLevel(
    sheetId: string,
    axis: WorksheetOutlineAxis,
    level: number,
  ): boolean {
    const sheet = this.state.sheets[sheetId];
    const groups = getWorksheetOutlineGroups(sheet, axis);
    if (!sheet || groups.length === 0 || !Number.isInteger(level)) return false;
    const depth = groups.reduce((maximum, group) => Math.max(
      maximum,
      getWorksheetOutlineGroupLevel(group, groups),
    ), 0);
    if (level < 1 || level > depth + 1) return false;

    const nextGroups = groups.map((group) => ({
      ...group,
      collapsed: getWorksheetOutlineGroupLevel(group, groups) >= level,
    }));
    if (nextGroups.every((group, index) => (
      group.collapsed === groups[index]?.collapsed
    ))) {
      return false;
    }

    const candidate = axis === "row"
      ? { ...sheet, rowGroups: nextGroups }
      : { ...sheet, columnGroups: nextGroups };
    const hidden = axis === "row"
      ? getWorksheetEffectiveHiddenRows(candidate)
      : getWorksheetEffectiveHiddenColumns(candidate);
    const limit = this.getOutlineAxisLimit(sheet, axis);
    let visible = 0;
    for (let index = 0; index < limit; index += 1) {
      if (!hidden[index]) visible += 1;
    }
    if (visible === 0) return false;

    this.updateDocument((document) => {
      const targetSheet = document.sheets[sheetId];
      if (!targetSheet) return;
      if (axis === "row") targetSheet.rowGroups = nextGroups;
      else targetSheet.columnGroups = nextGroups;
    }, { recalc: axis === "row" });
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
    return !!getWorksheetEffectiveHiddenRows(sheet)[row];
  }

  isRowManuallyHidden(sheetId: string, row: number): boolean {
    return !!this.state.sheets[sheetId]?.hiddenRows?.[row];
  }

  isRowFiltered(sheetId: string, row: number): boolean {
    return !!this.state.sheets[sheetId]?.filteredRows?.[row];
  }

  getEffectiveHiddenRows(sheetId: string): Record<number, boolean> {
    return getWorksheetEffectiveHiddenRows(this.state.sheets[sheetId]);
  }

  getEffectiveHiddenColumns(sheetId: string): Record<number, boolean> {
    return getWorksheetEffectiveHiddenColumns(this.state.sheets[sheetId]);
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
    return !!getWorksheetEffectiveHiddenColumns(this.state.sheets[sheetId])[col];
  }

  canInsertRows(sheetId: string, startRow: number, count: number = 1): boolean {
    const normalizedCount = this.normalizeStructuralCount(count);
    if (normalizedCount === null) return false;
    const edit = this.createRowStructuralEdit(sheetId, startRow, normalizedCount, "insert");
    return edit !== null && this.canApplyRowStructuralEdit(edit);
  }

  insertRows(sheetId: string, startRow: number, count: number = 1): boolean {
    const normalizedCount = this.normalizeStructuralCount(count);
    if (normalizedCount === null) return false;
    return this.applyRowStructuralEdit(sheetId, startRow, normalizedCount, "insert");
  }

  canDeleteRows(sheetId: string, startRow: number, count: number = 1): boolean {
    const normalizedCount = this.normalizeStructuralCount(count);
    if (normalizedCount === null) return false;
    const edit = this.createRowStructuralEdit(sheetId, startRow, normalizedCount, "delete");
    return edit !== null && this.canApplyRowStructuralEdit(edit);
  }

  deleteRows(sheetId: string, startRow: number, count: number = 1): boolean {
    const normalizedCount = this.normalizeStructuralCount(count);
    if (normalizedCount === null) return false;
    return this.applyRowStructuralEdit(sheetId, startRow, normalizedCount, "delete");
  }

  canInsertColumns(sheetId: string, startCol: number, count: number = 1): boolean {
    const normalizedCount = this.normalizeStructuralCount(count);
    if (normalizedCount === null) return false;
    const edit = this.createColumnStructuralEdit(sheetId, startCol, normalizedCount, "insert");
    return edit !== null && this.canApplyColumnStructuralEdit(edit);
  }

  insertColumns(sheetId: string, startCol: number, count: number = 1): boolean {
    const normalizedCount = this.normalizeStructuralCount(count);
    if (normalizedCount === null) return false;
    return this.applyColumnStructuralEdit(sheetId, startCol, normalizedCount, "insert");
  }

  canDeleteColumns(sheetId: string, startCol: number, count: number = 1): boolean {
    const normalizedCount = this.normalizeStructuralCount(count);
    if (normalizedCount === null) return false;
    const edit = this.createColumnStructuralEdit(sheetId, startCol, normalizedCount, "delete");
    return edit !== null && this.canApplyColumnStructuralEdit(edit);
  }

  deleteColumns(sheetId: string, startCol: number, count: number = 1): boolean {
    const normalizedCount = this.normalizeStructuralCount(count);
    if (normalizedCount === null) return false;
    return this.applyColumnStructuralEdit(sheetId, startCol, normalizedCount, "delete");
  }

  canInsertCells(
    sheetId: string,
    range: SelectionRange,
    shift: WorkbookCellInsertShift,
  ): boolean {
    const edit = this.createCellShiftStructuralEdit(sheetId, range, "insert", shift);
    return edit !== null && this.canApplyCellShiftStructuralEdit(edit);
  }

  insertCells(
    sheetId: string,
    range: SelectionRange,
    shift: WorkbookCellInsertShift,
  ): boolean {
    const edit = this.createCellShiftStructuralEdit(sheetId, range, "insert", shift);
    return edit !== null && this.applyCellShiftStructuralEdit(edit);
  }

  canDeleteCells(
    sheetId: string,
    range: SelectionRange,
    shift: WorkbookCellDeleteShift,
  ): boolean {
    const edit = this.createCellShiftStructuralEdit(sheetId, range, "delete", shift);
    return edit !== null && this.canApplyCellShiftStructuralEdit(edit);
  }

  deleteCells(
    sheetId: string,
    range: SelectionRange,
    shift: WorkbookCellDeleteShift,
  ): boolean {
    const edit = this.createCellShiftStructuralEdit(sheetId, range, "delete", shift);
    return edit !== null && this.applyCellShiftStructuralEdit(edit);
  }

  /**
   * Returns a worksheet by id.
   */
  getSheet(sheetId: string): Worksheet | undefined {
    return this.state.sheets[sheetId];
  }

  getWorksheetPrintSettings(sheetId: string): WorksheetPrintSettings | null {
    const sheet = this.state.sheets[sheetId];
    return sheet ? cloneWorksheetPrintSettings(sheet.printSettings) : null;
  }

  setWorksheetPrintSettings(
    sheetId: string,
    settings: Partial<WorksheetPrintSettings>,
  ): boolean {
    const sheet = this.state.sheets[sheetId];
    if (!sheet) return false;
    const current = normalizeWorksheetPrintSettings(sheet.printSettings);
    const next = normalizeWorksheetPrintSettings(
      { ...current, ...settings },
      this.state.config,
    );
    if (JSON.stringify(current) === JSON.stringify(next)) return false;

    this.updateDocument((document) => {
      document.sheets[sheetId]!.printSettings = next;
    }, { recalc: false, reapplyFilters: false });
    return true;
  }

  getWorksheetProtection(sheetId: string): WorksheetProtection | null {
    const sheet = this.state.sheets[sheetId];
    return sheet ? cloneWorksheetProtection(sheet.protection) ?? null : null;
  }

  setWorksheetProtection(
    sheetId: string,
    protection: (
      Omit<Partial<WorksheetProtection>, "permissions">
      & { permissions?: Partial<WorksheetProtection["permissions"]> }
    ) | null,
  ): boolean {
    const sheet = this.state.sheets[sheetId];
    if (!sheet) return false;
    const current = normalizeWorksheetProtection(sheet.protection, this.state.config);
    const next = protection === null
      ? undefined
      : normalizeWorksheetProtection({
          ...current,
          ...protection,
          permissions: {
            ...current?.permissions,
            ...protection.permissions,
          } as WorksheetProtection["permissions"],
        }, this.state.config);
    if (JSON.stringify(current) === JSON.stringify(next)) return false;

    this.updateDocument((document) => {
      const target = document.sheets[sheetId];
      if (!target) return;
      if (next) target.protection = next;
      else delete target.protection;
    }, { recalc: false, reapplyFilters: false });
    return true;
  }

  getCellProtection(
    sheetId: string,
    coord: CellCoord,
  ): { locked: boolean; hiddenFormula: boolean } | null {
    const sheet = this.state.sheets[sheetId];
    if (!sheet) return null;
    const target = this.resolveSheetCoord(sheet, coord);
    const format = sheet.cells[cellKey(target.row, target.col)]?.format;
    return {
      locked: format?.locked !== false,
      hiddenFormula: format?.hiddenFormula === true,
    };
  }

  setCellProtection(
    sheetId: string,
    coords: Iterable<CellCoord>,
    protection: Partial<{ locked: boolean; hiddenFormula: boolean }> | null,
  ): CellWriteResult {
    return this.formatCells(sheetId, coords, protection
      ? {
          ...(typeof protection.locked === "boolean" ? { locked: protection.locked } : {}),
          ...(typeof protection.hiddenFormula === "boolean"
            ? { hiddenFormula: protection.hiddenFormula }
            : {}),
        }
      : { locked: undefined, hiddenFormula: undefined });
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

  getCurrentRegionWithinCellLimit(
    sheetId: string,
    coord: CellCoord,
    maxCells: number,
  ): WorksheetCurrentRegionWithinCellLimitResult {
    return getWorksheetCurrentRegionWithinCellLimit(
      this.state.sheets[sheetId],
      coord,
      this.state.config,
      maxCells,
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
    const match = this.getPivotGeneratedCell(sheetId, row, col);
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

    const storedFormat = cloneCellFormat(storedCell?.format);
    const generatedFormat = {
      ...(match.cell.indentLevel && match.cell.indentLevel > 0
        ? { indent: match.cell.indentLevel }
        : {}),
      ...(match.cell.displayFormat
        ? { displayFormat: match.cell.displayFormat }
        : {}),
    };
    const format = Object.keys(generatedFormat).length > 0
      ? mergeCellFormats(storedFormat, generatedFormat)
      : storedFormat;
    return {
      input: "",
      value: clonePivotCellValue(match.cell.value),
      ...(match.cell.source ? { source: { ...match.cell.source } } : {}),
      ...(format ? { format } : {}),
    };
  }

  private hasPivotGeneratedRegionIntersection(
    sheetId: string,
    bounds: RectBounds,
  ): boolean {
    return this.pivotOrchestrator.hasGeneratedRegionIntersection(sheetId, bounds);
  }

  private getCellWriteValidationInput(write: CellWrite): string | null {
    switch (write.kind) {
      case "input":
      case "literal-value":
        return write.input;
      case "value-input":
        return write.displayText;
      case "clear-input":
      case "delete":
        return "";
      case "format":
        return null;
    }
  }

  private createDataValidationError(
    sheetId: string,
    coord: CellCoord,
    result: DataValidationCheckResult,
  ): DataValidationError {
    const rule = result.rule;
    const values = rule?.condition.kind === "list"
      ? (result.sourceError ? "" : this.resolveDataValidationSource(rule.condition.source, sheetId).values.join(", "))
      : "";
    const usesDefaultBooleanMessage = rule?.condition.kind === "boolean"
      && result.message?.message === undefined;
    const usesDefaultNumericMessage = rule?.condition.kind === "number"
      && result.message?.message === undefined;
    const usesDefaultCustomFormulaMessage = rule?.condition.kind === "customFormula"
      && result.message?.message === undefined;
    const defaultNumericFeedback = rule?.condition.kind === "number"
      ? getDefaultNumericDataValidationFeedback(rule.condition.mode, "error")
      : null;
    return {
      code: "dataValidation",
      message: result.sourceError?.message
        ?? result.message?.message
        ?? (rule?.condition.kind === "boolean"
          ? "Enter TRUE or FALSE."
          : rule?.condition.kind === "number"
            ? defaultNumericFeedback!.message
            : rule?.condition.kind === "customFormula"
              ? "Enter a value that satisfies the custom formula."
            : `Choose one of: ${values}`),
      sheetId,
      coord: { row: coord.row, col: coord.col },
      ruleId: rule?.id ?? "",
      behavior: result.behavior ?? "reject",
      ...(rule?.condition.kind ? { conditionKind: rule.condition.kind } : {}),
      ...(usesDefaultBooleanMessage ? { messageCode: "booleanError" as const } : {}),
      ...(usesDefaultNumericMessage
        ? { messageCode: defaultNumericFeedback!.messageCode }
        : {}),
      ...(usesDefaultCustomFormulaMessage
        ? { messageCode: "customFormulaError" as const }
        : {}),
      ...(result.sourceError ? { sourceError: result.sourceError } : {}),
    };
  }

  private createDataValidationWarning(
    sheetId: string,
    coord: CellCoord,
    result: DataValidationCheckResult,
  ): DataValidationWarning {
    const rule = result.rule;
    const values = rule?.condition.kind === "list"
      ? (result.sourceError ? "" : this.resolveDataValidationSource(rule.condition.source, sheetId).values.join(", "))
      : "";
    const usesDefaultBooleanMessage = rule?.condition.kind === "boolean"
      && result.message?.message === undefined;
    const usesDefaultNumericMessage = rule?.condition.kind === "number"
      && result.message?.message === undefined;
    const usesDefaultCustomFormulaMessage = rule?.condition.kind === "customFormula"
      && result.message?.message === undefined;
    const defaultNumericFeedback = rule?.condition.kind === "number"
      ? getDefaultNumericDataValidationFeedback(rule.condition.mode, "warning")
      : null;
    return {
      code: "dataValidationWarning",
      message: result.sourceError?.message
        ?? result.message?.message
        ?? (rule?.condition.kind === "boolean"
          ? "This value is not TRUE or FALSE."
          : rule?.condition.kind === "number"
            ? defaultNumericFeedback!.message
            : rule?.condition.kind === "customFormula"
              ? "This value does not satisfy the custom formula."
            : `This value is not in the allowed list: ${values}`),
      sheetId,
      coord: { row: coord.row, col: coord.col },
      ruleId: rule?.id ?? "",
      behavior: "warn",
      ...(rule?.condition.kind ? { conditionKind: rule.condition.kind } : {}),
      ...(usesDefaultBooleanMessage ? { messageCode: "booleanWarning" as const } : {}),
      ...(usesDefaultNumericMessage
        ? { messageCode: defaultNumericFeedback!.messageCode }
        : {}),
      ...(usesDefaultCustomFormulaMessage
        ? { messageCode: "customFormulaWarning" as const }
        : {}),
      ...(result.sourceError ? { sourceError: result.sourceError } : {}),
    };
  }

  private rejectProtectedPivotCellWrites(
    targets: Iterable<Pick<CellWriteBase, "sheetId" | "row" | "col">>,
  ): CellWriteResult | null {
    if (Object.keys(this.state.pivotTables).length === 0) return null;
    for (const target of targets) {
      const match = this.getPivotGeneratedCell(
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

  getNamedRange(name: string, worksheetId?: string | null): NamedRange | undefined {
    const namedRange = resolveNamedRange(this.state.namedRanges, name, worksheetId);
    return namedRange
      ? {
          ...namedRange,
          start: { ...namedRange.start },
          end: { ...namedRange.end },
          ...(namedRange.scope?.kind === "worksheet"
            ? { scope: { kind: "worksheet" as const, sheetId: namedRange.scope.sheetId } }
            : namedRange.scope?.kind === "workbook"
              ? { scope: { kind: "workbook" as const } }
              : {}),
          ...(namedRange.source ? { source: { ...namedRange.source } } : {}),
          ...(namedRange.baseCell ? { baseCell: { ...namedRange.baseCell } } : {}),
        }
      : undefined;
  }

  getNamedRangeByStorageKey(storageKey: string): NamedRange | undefined {
    const namedRange = this.state.namedRanges[storageKey];
    return namedRange
      ? {
          ...namedRange,
          start: { ...namedRange.start },
          end: { ...namedRange.end },
          ...(namedRange.scope?.kind === "worksheet"
            ? { scope: { kind: "worksheet" as const, sheetId: namedRange.scope.sheetId } }
            : namedRange.scope?.kind === "workbook"
              ? { scope: { kind: "workbook" as const } }
              : {}),
          ...(namedRange.source ? { source: { ...namedRange.source } } : {}),
          ...(namedRange.baseCell ? { baseCell: { ...namedRange.baseCell } } : {}),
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
        ...(namedRange.scope?.kind === "worksheet"
          ? { scope: { kind: "worksheet" as const, sheetId: namedRange.scope.sheetId } }
          : namedRange.scope?.kind === "workbook"
            ? { scope: { kind: "workbook" as const } }
            : {}),
        ...(namedRange.source ? { source: { ...namedRange.source } } : {}),
        ...(namedRange.baseCell ? { baseCell: { ...namedRange.baseCell } } : {}),
      };
    }
    return result;
  }

  evaluateDefinedNameValue(
    storageKey: string,
    contextSheetId: string = this.state.sheetOrder[0],
    contextCell: CellCoord = { row: 0, col: 0 },
  ): CellValue | undefined {
    const namedRange = this.state.namedRanges[storageKey];
    if (!namedRange) return undefined;
    if (namedRange.referenceError) return new SpreadsheetError(ErrorType.REF);
    if (!namedRange.refersTo) {
      return this.state.sheets[namedRange.sheetId]
        ?.cells[cellKey(namedRange.start.row, namedRange.start.col)]
        ?.value ?? null;
    }

    const snapshot = cloneDocument(this.state);
    const evaluationSheetId = snapshot.sheets[contextSheetId]
      ? contextSheetId
      : snapshot.sheetOrder[0];
    const evaluationSheet = snapshot.sheets[evaluationSheetId];
    if (!evaluationSheet) return new SpreadsheetError(ErrorType.REF);
    const contextCoord = this.resolveSheetCoord(evaluationSheet, contextCell);
    const coord = {
      row: (evaluationSheet.gridRows ?? snapshot.config.rows) + 1,
      col: (evaluationSheet.gridCols ?? snapshot.config.cols) + 1,
    };
    const snapshotNamedRange = snapshot.namedRanges[storageKey];
    if (snapshotNamedRange?.refersTo) {
      const originalBaseCell = namedRange.baseCell ?? namedRange.start;
      snapshot.namedRanges[storageKey] = {
        ...snapshotNamedRange,
        baseCell: {
          row: coord.row - contextCoord.row + originalBaseCell.row,
          col: coord.col - contextCoord.col + originalBaseCell.col,
        },
      };
    }
    const scope = getNamedRangeScope(namedRange);
    let qualifier: string;
    if (scope.kind === "worksheet") {
      const scopeSheet = snapshot.sheets[scope.sheetId];
      if (!scopeSheet) return new SpreadsheetError(ErrorType.REF);
      qualifier = `'${scopeSheet.name.replace(/'/g, "''")}'`;
    } else {
      qualifier = "MSHEET_WORKBOOK";
      while (Object.values(snapshot.sheets).some(
        (sheet) => sheet.name.toUpperCase() === qualifier,
      )) qualifier = `_${qualifier}`;
    }
    const key = cellKey(coord.row, coord.col);
    evaluationSheet.cells[key] = {
      input: `=${qualifier}!${namedRange.name}`,
      value: null,
    };
    parseInput(
      evaluationSheet.cells[key],
      this.numericBackend,
      this.locale,
      this.dateOrderPreference,
      this.decimalSeparator,
      this.thousandsSeparator,
      this.functionLanguage,
      "canonical",
      this.formulaFunctionRegistry,
    );
    const formulaPlan = rebuildFormulaRecalcPlan(
      snapshot.sheets,
      snapshot.sheetOrder,
      snapshot.namedRanges,
      this.formulaFunctionRegistry,
      snapshot.tables,
      qualifier,
    );
    recalculate(snapshot.sheets, snapshot.sheetOrder, this.numericBackend, {
      locale: this.locale,
      dateOrderPreference: this.dateOrderPreference,
      decimalSeparator: this.decimalSeparator,
      thousandsSeparator: this.thousandsSeparator,
      namedRanges: snapshot.namedRanges,
      tables: snapshot.tables,
      formulaPlan,
      functionRegistry: this.formulaFunctionRegistry,
      resolvePivotData: (request) => this.resolveFormulaPivotData(request),
      workbookName: qualifier,
    });
    return evaluationSheet.cells[key]?.value;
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
    this.runtimeRevision += 1;
    for (const fn of this.listeners) fn();
  }

  private normalizeStructuralCount(count: number): number | null {
    if (!Number.isFinite(count)) return null;
    return Math.max(1, Math.floor(count));
  }

  private createCellShiftStructuralEdit(
    sheetId: string,
    range: SelectionRange,
    kind: RowStructuralEditKind,
    shift: WorkbookCellInsertShift | WorkbookCellDeleteShift,
  ): StructuralEdit | null {
    const sheet = this.state.sheets[sheetId];
    if (!sheet) return null;
    const bounds = normalizeBounds(range);
    const { rows, cols } = this.getSheetGridSize(sheetId);
    if (
      !Number.isInteger(bounds.topLeft.row)
      || !Number.isInteger(bounds.topLeft.col)
      || !Number.isInteger(bounds.bottomRight.row)
      || !Number.isInteger(bounds.bottomRight.col)
      || bounds.topLeft.row < 0
      || bounds.topLeft.col < 0
      || bounds.bottomRight.row >= rows
      || bounds.bottomRight.col >= cols
    ) {
      return null;
    }

    const axis = shift === "down" || shift === "up" ? "row" : "column";
    return axis === "row"
      ? {
          axis,
          kind,
          start: bounds.topLeft.row,
          count: bounds.bottomRight.row - bounds.topLeft.row + 1,
          limit: rows,
          targetSheetId: sheetId,
          targetSheetName: sheet.name,
          orthogonalStart: bounds.topLeft.col,
          orthogonalEnd: bounds.bottomRight.col,
        }
      : {
          axis,
          kind,
          start: bounds.topLeft.col,
          count: bounds.bottomRight.col - bounds.topLeft.col + 1,
          limit: cols,
          targetSheetId: sheetId,
          targetSheetName: sheet.name,
          orthogonalStart: bounds.topLeft.row,
          orthogonalEnd: bounds.bottomRight.row,
        };
  }

  private getStructuralLaneRelation(
    bounds: RectBounds,
    edit: StructuralEdit,
  ): "outside" | "contained" | "partial" {
    if (edit.orthogonalStart === undefined || edit.orthogonalEnd === undefined) {
      return "contained";
    }
    const start = edit.axis === "row" ? bounds.topLeft.col : bounds.topLeft.row;
    const end = edit.axis === "row" ? bounds.bottomRight.col : bounds.bottomRight.row;
    if (end < edit.orthogonalStart || start > edit.orthogonalEnd) return "outside";
    return start >= edit.orthogonalStart && end <= edit.orthogonalEnd
      ? "contained"
      : "partial";
  }

  private isBoundsAffectedByStructuralEdit(
    bounds: RectBounds,
    edit: StructuralEdit,
  ): boolean {
    if (this.getStructuralLaneRelation(bounds, edit) === "outside") return false;
    const end = edit.axis === "row" ? bounds.bottomRight.row : bounds.bottomRight.col;
    return end >= edit.start;
  }

  private canApplyCellShiftStructuralEdit(edit: StructuralEdit): boolean {
    const sheet = this.state.sheets[edit.targetSheetId];
    if (!sheet) return false;

    const structuredBounds = [
      ...Object.values(sheet.merges).map((merge) => normalizeBounds(merge)),
      ...Object.values(this.state.tables)
        .filter((table) => table.sheetId === edit.targetSheetId)
        .map((table) => getSpreadsheetTableBounds(table)),
      ...Object.values(this.state.pivotSources)
        .filter((source): source is PivotRangeSource => (
          source.kind === "range" && source.sheetId === edit.targetSheetId
        ))
        .map((source) => normalizeBounds(source.range)),
      ...(sheet.filters ? [normalizeBounds(sheet.filters.range)] : []),
    ];
    if (structuredBounds.some((bounds) => (
      this.isBoundsAffectedByStructuralEdit(bounds, edit)
      && this.getStructuralLaneRelation(bounds, edit) === "partial"
    ))) {
      return false;
    }

    if (!this.canApplyPivotStructuralEdit(edit)) return false;
    const nextTables = edit.axis === "row"
      ? this.transformTablesForRowStructuralEdit(this.state.tables, edit)
      : this.transformTablesForColumnStructuralEdit(
          this.state.tables,
          this.state.sheets,
          edit,
        );
    if (this.tablesOverlap(nextTables)) return false;
    const nextPivotSources = this.transformPivotSourcesForStructuralEdit(
      this.state.pivotSources,
      this.state.tables,
      nextTables,
      edit,
    );
    return !this.invalidatesPivotSourceBindings(nextPivotSources, nextTables);
  }

  private normalizeFreezePaneCount(count: number, limit: number): number {
    if (!Number.isFinite(count)) return 0;
    return Math.max(0, Math.min(Math.floor(count), Math.max(0, limit - 1)));
  }

  private applyCellShiftStructuralEdit(edit: StructuralEdit): boolean {
    if (!this.canApplyCellShiftStructuralEdit(edit)) return false;
    const grid = this.getSheetGridSize(edit.targetSheetId);

    const nextTables = edit.axis === "row"
      ? this.transformTablesForRowStructuralEdit(this.state.tables, edit)
      : this.transformTablesForColumnStructuralEdit(
          this.state.tables,
          this.state.sheets,
          edit,
        );
    const nextPivotSources = this.transformPivotSourcesForStructuralEdit(
      this.state.pivotSources,
      this.state.tables,
      nextTables,
      edit,
    );
    const nextPivotTables = this.transformPivotTablesForStructuralEdit(
      this.state.pivotTables,
      edit,
    );
    const nextPivotResultStates = this.transformPivotResultStatesForStructuralEdit(
      nextPivotTables,
      edit,
    );
    const deletedColumnInvalidations = edit.axis === "column"
      ? this.getDeletedTableColumnInvalidationsForColumnStructuralEdit(
          this.state.tables,
          edit,
        )
      : [];

    this.updateDocument((document) => {
      const transformed = applyStructuralEditToWorkbook(
        document.sheets,
        document.namedRanges,
        edit,
        {
          rows: grid.rows,
          cols: grid.cols,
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
      document.tables = edit.axis === "row"
        ? this.transformTablesForRowStructuralEdit(document.tables, edit)
        : this.transformTablesForColumnStructuralEdit(
            document.tables,
            document.sheets,
            edit,
          );
      document.pivotSources = nextPivotSources;
      document.pivotTables = nextPivotTables;
      this.pivotOrchestrator.replaceRuntimeResultStates(nextPivotResultStates);
      if (deletedColumnInvalidations.length > 0) {
        this.rewriteDeletedTableColumnReferences(document, deletedColumnInvalidations);
      }
      for (const table of Object.values(document.tables)) {
        if (table.sheetId !== edit.targetSheetId) continue;
        if (edit.axis === "column") {
          this.ensureTableHeaderCells(document, table);
        }
        this.refreshTableCalculatedColumnFormulasFromBody(document, table);
        this.applyTableCalculatedColumnCells(document, table);
        if (table.showTotals) {
          this.applyTableTotalRowCells(document, table);
        }
      }
      this.rebuildFormulaPlan(document);
    }, { formulaPlan: "preserve", invalidateAllPivotSources: true });

    return true;
  }

  private applyRowStructuralEdit(
    sheetId: string,
    startRow: number,
    count: number,
    kind: RowStructuralEditKind,
    tableOverride?: RowStructuralTableOverride,
  ): boolean {
    const edit = this.createRowStructuralEdit(sheetId, startRow, count, kind);
    if (!edit || !this.canApplyRowStructuralEdit(edit, tableOverride)) return false;
    const grid = this.getSheetGridSize(sheetId);
    const nextTables = this.transformTablesForRowStructuralEdit(
      this.state.tables,
      edit,
      tableOverride,
    );
    const nextPivotSources = this.transformPivotSourcesForStructuralEdit(
      this.state.pivotSources,
      this.state.tables,
      nextTables,
      edit,
    );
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
          rows: grid.rows,
          cols: grid.cols,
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
      this.pivotOrchestrator.replaceRuntimeResultStates(nextPivotResultStates);
      for (const table of Object.values(document.tables)) {
        if (table.sheetId !== sheetId) continue;
        this.refreshTableCalculatedColumnFormulasFromBody(document, table);
        this.applyTableCalculatedColumnCells(document, table);
        if (table.showTotals) {
          this.applyTableTotalRowCells(document, table);
        }
      }
      this.rebuildFormulaPlan(document);
    }, { formulaPlan: "preserve", invalidateAllPivotSources: true });

    return true;
  }

  private applyColumnStructuralEdit(
    sheetId: string,
    startCol: number,
    count: number,
    kind: RowStructuralEditKind,
    tableOverride?: ColumnStructuralTableOverride,
  ): boolean {
    const edit = this.createColumnStructuralEdit(sheetId, startCol, count, kind);
    if (!edit || !this.canApplyColumnStructuralEdit(edit, tableOverride)) return false;
    const grid = this.getSheetGridSize(sheetId);
    const nextTables = this.transformTablesForColumnStructuralEdit(
      this.state.tables,
      this.state.sheets,
      edit,
      tableOverride,
    );
    const nextPivotSources = this.transformPivotSourcesForStructuralEdit(
      this.state.pivotSources,
      this.state.tables,
      nextTables,
      edit,
    );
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
          rows: grid.rows,
          cols: grid.cols,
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
      this.pivotOrchestrator.replaceRuntimeResultStates(nextPivotResultStates);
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
    }, { formulaPlan: "preserve", invalidateAllPivotSources: true });

    return true;
  }

  private createRowStructuralEdit(
    sheetId: string,
    startRow: number,
    count: number,
    kind: RowStructuralEditKind,
  ): StructuralEdit | null {
    const sheet = this.state.sheets[sheetId];
    if (!sheet) return null;
    const { rows } = this.getSheetGridSize(sheetId);
    if (startRow < 0 || startRow >= rows) return null;
    return {
      axis: "row",
      kind,
      start: startRow,
      count,
      limit: rows,
      targetSheetId: sheetId,
      targetSheetName: sheet.name,
    };
  }

  private createColumnStructuralEdit(
    sheetId: string,
    startCol: number,
    count: number,
    kind: RowStructuralEditKind,
  ): StructuralEdit | null {
    const sheet = this.state.sheets[sheetId];
    if (!sheet) return null;
    const { cols } = this.getSheetGridSize(sheetId);
    if (startCol < 0 || startCol >= cols) return null;
    return {
      axis: "column",
      kind,
      start: startCol,
      count,
      limit: cols,
      targetSheetId: sheetId,
      targetSheetName: sheet.name,
    };
  }

  private canApplyRowStructuralEdit(
    edit: StructuralEdit,
    tableOverride?: RowStructuralTableOverride,
  ): boolean {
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
    return !this.invalidatesPivotSourceBindings(nextPivotSources, nextTables);
  }

  private canApplyColumnStructuralEdit(
    edit: StructuralEdit,
    tableOverride?: ColumnStructuralTableOverride,
  ): boolean {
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
    return !this.invalidatesPivotSourceBindings(nextPivotSources, nextTables);
  }

  private canApplyPivotStructuralEdit(edit: StructuralEdit): boolean {
    for (const pivotTable of Object.values(this.state.pivotTables)) {
      if (pivotTable.sheetId !== edit.targetSheetId) continue;

      const resultState = this.pivotOrchestrator
        .getRuntimeResultStateSnapshot(pivotTable.id);
      const region = resultState?.region;
      const bounds = normalizeBounds(region?.range ?? {
        start: pivotTable.anchor,
        end: pivotTable.anchor,
      });
      const relation = this.getStructuralLaneRelation(bounds, edit);
      if (relation === "outside" || !this.isBoundsAffectedByStructuralEdit(bounds, edit)) {
        continue;
      }
      if (relation === "partial") return false;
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
        const currentResult = this.pivotOrchestrator
          .getRuntimeResultStateSnapshot(pivotTable.id);
        const bounds = normalizeBounds(currentResult?.region?.range ?? {
          start: pivotTable.anchor,
          end: pivotTable.anchor,
        });
        if (!this.isBoundsAffectedByStructuralEdit(bounds, edit)) {
          nextPivotTables[nextPivotTable.id] = nextPivotTable;
          continue;
        }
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
      const previous = this.pivotOrchestrator
        .getRuntimeResultStateSnapshot(pivotTable.id);
      if (!previous) continue;

      const next = previous;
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
          && isPivotPlacementError(next.lastRefreshError)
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

      if (!this.isBoundsAffectedByStructuralEdit(normalizeBounds(source.range), edit)) {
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
      if (
        tableOverride?.tableId !== table.id
        && !this.isBoundsAffectedByStructuralEdit(currentBounds, edit)
      ) {
        nextTables[table.id] = this.cloneTable(table);
        continue;
      }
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
      if (
        tableOverride?.tableId !== table.id
        && !this.isBoundsAffectedByStructuralEdit(currentBounds, edit)
      ) {
        nextTables[table.id] = this.cloneTable(table);
        continue;
      }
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
      if (!this.isBoundsAffectedByStructuralEdit(bounds, edit)) continue;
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

  private nextDefaultTableName(): string {
    let index = 1;
    while (!this.isTableNameAvailable(`Table${index}`)) {
      index += 1;
    }
    return `Table${index}`;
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

  private normalizeRangeDuplicateColumnIndexes(
    bounds: RectBounds,
    columnIndexes: readonly number[],
  ): number[] {
    const columnCount = bounds.bottomRight.col - bounds.topLeft.col + 1;
    return [...new Set(columnIndexes)]
      .filter((index) => Number.isInteger(index) && index >= 0 && index < columnCount)
      .sort((left, right) => left - right);
  }

  private normalizeTrimWhitespaceRanges(
    sheetId: string,
    ranges: readonly SelectionRange[],
  ): SelectionRange[] | null {
    if (!this.state.sheets[sheetId] || ranges.length === 0) return null;
    for (const range of ranges) {
      if (
        !Number.isInteger(range.start.row)
        || !Number.isInteger(range.start.col)
        || !Number.isInteger(range.end.row)
        || !Number.isInteger(range.end.col)
      ) {
        return null;
      }
    }

    const grid = this.getSheetGridSize(sheetId);
    const normalized = coalesceSelectionRanges(ranges);
    let cellCount = 0;
    for (const range of normalized) {
      const bounds = normalizeBounds(range);
      if (
        bounds.topLeft.row < 0
        || bounds.topLeft.col < 0
        || bounds.bottomRight.row >= grid.rows
        || bounds.bottomRight.col >= grid.cols
        || this.hasPivotGeneratedRegionIntersection(sheetId, bounds)
      ) {
        return null;
      }
      cellCount += (bounds.bottomRight.row - bounds.topLeft.row + 1)
        * (bounds.bottomRight.col - bounds.topLeft.col + 1);
      if (cellCount > MAX_TRIM_WHITESPACE_CELLS) return null;
    }
    return normalized.map((range) => ({
      start: { ...range.start },
      end: { ...range.end },
    }));
  }

  private isDurableLiteralTextCell(cell: CellData | undefined): cell is CellData & {
    value: string;
  } {
    if (!cell || typeof cell.value !== "string" || cell.input === "") return false;
    return cell.source?.kind === "text" || cell.source === undefined;
  }

  private trimOrdinarySpaces(text: string): string {
    return text.replace(/ +/g, " ").replace(/^ | $/g, "");
  }

  private getRangeRemoveDuplicatesRowPlan(
    sheet: Worksheet,
    bounds: RectBounds,
    dataStartRow: number,
    columnIndexes: readonly number[],
  ): { duplicateRows: number[]; keepRows: number[] } {
    const seen = new Set<string>();
    const duplicateRows: number[] = [];
    const keepRows: number[] = [];

    for (let row = dataStartRow; row <= bounds.bottomRight.row; row += 1) {
      const key = JSON.stringify(columnIndexes.map((columnIndex) => {
        const col = bounds.topLeft.col + columnIndex;
        return this.getRemoveDuplicatesValueKey(sheet.cells[cellKey(row, col)]?.value ?? null);
      }));
      if (seen.has(key)) {
        duplicateRows.push(row);
      } else {
        seen.add(key);
        keepRows.push(row);
      }
    }

    return { duplicateRows, keepRows };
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

  private applyRangeRemoveDuplicatesRows(
    document: SpreadsheetDocumentState,
    sheetId: string,
    bounds: RectBounds,
    dataStartRow: number,
    keepRows: readonly number[],
  ): void {
    const sheet = document.sheets[sheetId];
    if (!sheet) return;

    const rowSnapshots = new Map<number, Map<number, CellData | undefined>>();
    for (const sourceRow of keepRows) {
      const snapshot = new Map<number, CellData | undefined>();
      for (let col = bounds.topLeft.col; col <= bounds.bottomRight.col; col += 1) {
        const cell = sheet.cells[cellKey(sourceRow, col)];
        snapshot.set(col, cell ? this.cloneSortedCell(cell) : undefined);
      }
      rowSnapshots.set(sourceRow, snapshot);
    }

    for (let offset = 0; offset < keepRows.length; offset += 1) {
      const sourceRow = keepRows[offset]!;
      const destinationRow = dataStartRow + offset;
      const snapshot = rowSnapshots.get(sourceRow);
      if (!snapshot) continue;

      for (let col = bounds.topLeft.col; col <= bounds.bottomRight.col; col += 1) {
        const key = cellKey(destinationRow, col);
        const sourceCell = snapshot.get(col);
        if (!sourceCell) {
          delete sheet.cells[key];
          continue;
        }
        sheet.cells[key] = this.prepareSortedCell(sourceCell, sourceRow, destinationRow);
      }
    }

    for (let row = dataStartRow + keepRows.length; row <= bounds.bottomRight.row; row += 1) {
      for (let col = bounds.topLeft.col; col <= bounds.bottomRight.col; col += 1) {
        delete sheet.cells[cellKey(row, col)];
      }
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
      this.rewriteDataValidationFormulaConditions(worksheet, (formula, rule) => {
        const includeImplicit = (
          worksheet.id === table.sheetId
          && rule.ranges.some((range) => (
            doBoundsIntersect(tableBounds, normalizeBounds(range))
          ))
        );
        let nextFormula = formula;
        for (const rename of renames) {
          nextFormula = renameTableColumnRefsInFormula(nextFormula, {
            tableName: table.name,
            oldColumnName: rename.oldName,
            newColumnName: rename.newName,
            includeImplicit,
          });
        }
        return nextFormula;
      });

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
      this.rewriteDataValidationFormulaConditions(worksheet, (formula, rule) => {
        let nextFormula = formula;
        for (const invalidation of invalidations) {
          const table = document.tables[invalidation.tableId];
          const includeImplicit = (
            !!table
            && worksheet.id === table.sheetId
            && rule.ranges.some((range) => (
              doBoundsIntersect(getSpreadsheetTableBounds(table), normalizeBounds(range))
            ))
          );
          nextFormula = invalidateTableColumnRefsInFormula(nextFormula, {
            tableName: invalidation.tableName,
            columnNames: invalidation.columnNames,
            includeImplicit,
          });
        }
        return nextFormula;
      });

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

  private rewriteDataValidationFormulaConditions(
    worksheet: Worksheet,
    rewriteFormula: (formula: string, rule: DataValidationRule) => string,
  ): void {
    for (const rule of worksheet.dataValidationRules ?? []) {
      if (rule.condition.kind === "customFormula") {
        const formula = rewriteFormula(rule.condition.formula, rule);
        if (formula !== rule.condition.formula) {
          rule.condition = { ...rule.condition, formula };
        }
        continue;
      }
      if (rule.condition.kind !== "number") continue;

      const rewriteOperand = (operand: DataValidationOperand): DataValidationOperand => {
        if (operand.kind === "literal") return operand;
        const formula = rewriteFormula(operand.formula, rule);
        return formula === operand.formula ? operand : { kind: "formula", formula };
      };
      const operand = rewriteOperand(rule.condition.operand);
      const operand2 = rule.condition.operand2
        ? rewriteOperand(rule.condition.operand2)
        : undefined;
      if (operand === rule.condition.operand && operand2 === rule.condition.operand2) continue;
      rule.condition = {
        ...rule.condition,
        operand,
        ...(operand2 ? { operand2 } : {}),
      };
    }
  }

  private syncTableCellWriteMutations(
    document: SpreadsheetDocumentState,
    headerSyncTargets: readonly { sheetId: string; coord: CellCoord }[],
    autoExpansionTargets: readonly TableAutoExpansionCellEdit[],
    syncFormulaPlan = true,
  ): void {
    const autoExpandedTableIds = this.syncTableAutoExpansionForCellEdits(
      document,
      autoExpansionTargets,
      syncFormulaPlan,
    );
    const calculatedColumnEdits: TableCalculatedColumnCellEdit[] = [];
    const seen = new Set<string>();
    for (const target of headerSyncTargets) {
      const key = `${target.sheetId}!${cellKey(target.coord.row, target.coord.col)}`;
      if (seen.has(key)) continue;
      seen.add(key);
      this.syncTableHeaderForCellEdit(
        document,
        target.sheetId,
        target.coord,
        syncFormulaPlan,
      );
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
    this.syncTableCalculatedColumnsForCellEdits(
      document,
      calculatedColumnEdits,
      syncFormulaPlan,
    );
    this.applyTableAutoExpansionFollowers(
      document,
      autoExpandedTableIds,
      syncFormulaPlan,
    );
    if (syncFormulaPlan && autoExpandedTableIds.size > 0) {
      this.rebuildFormulaPlan(document);
    }
  }

  private syncTableAutoExpansionForCellEdits(
    document: SpreadsheetDocumentState,
    edits: readonly TableAutoExpansionCellEdit[],
    syncFormulaPlan = true,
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
      if (!sheet || !cell || cell.input === "") continue;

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

      if (this.applyTableAutoExpansionBounds(
        document,
        plan.table,
        bounds,
        syncFormulaPlan,
      )) {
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
    syncFormulaPlan = true,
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

    this.ensureTableHeaderCells(document, target, syncFormulaPlan);
    return true;
  }

  private applyTableAutoExpansionFollowers(
    document: SpreadsheetDocumentState,
    tableIds: ReadonlySet<string>,
    syncFormulaPlan = true,
  ): void {
    for (const tableId of tableIds) {
      const table = document.tables[tableId];
      if (!table) continue;

      this.applyTableCalculatedColumnCells(document, table, undefined, syncFormulaPlan);
      if (table.showTotals) {
        this.applyTableTotalRowCells(document, table, syncFormulaPlan);
      }
    }
  }

  private syncTableHeaderForCellEdit(
    document: SpreadsheetDocumentState,
    sheetId: string,
    coord: CellCoord,
    syncFormulaPlan = true,
  ): boolean {
    const table = this.findHeaderTableForCoord(document.tables, sheetId, coord);
    const sheet = document.sheets[sheetId];
    if (!table || !sheet) return false;

    const { columns, renames } = this.getSyncedTableHeaderColumns(sheet, table);
    if (renames.length === 0) return false;

    table.columns = columns;
    this.rewriteTableColumnReferences(document, table, renames);
    if (table.showTotals) {
      this.applyTableTotalRowCells(document, table, syncFormulaPlan);
    }
    if (syncFormulaPlan) {
      this.rebuildFormulaPlan(document);
    }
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
    syncFormulaPlan = true,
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
        if (syncFormulaPlan) {
          this.syncFormulaPlanCell(document, table.sheetId, key);
        }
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
    syncFormulaPlan = true,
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
        this.applyTableCalculatedColumnCells(
          document,
          group.table,
          group.columnIndex,
          syncFormulaPlan,
        );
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
    syncFormulaPlan = true,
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
      if (syncFormulaPlan) {
        this.syncFormulaPlanCell(document, table.sheetId, key);
      }
    }
  }

  private applyTableTotalRowCells(
    document: SpreadsheetDocumentState,
    table: SpreadsheetTable,
    syncFormulaPlan = true,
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
      if (syncFormulaPlan) {
        this.syncFormulaPlanCell(document, table.sheetId, key);
      }
    }
  }

  private isTableNameAvailable(name: string, excludeTableId?: string): boolean {
    if (!isValidSpreadsheetTableName(name)) return false;

    const key = normalizeSpreadsheetTableNameKey(name);
    if (Object.values(this.state.namedRanges).some(
      (namedRange) => normalizeNamedRangeKey(namedRange.name) === key,
    )) return false;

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
      visibility: "visible",
      showGridlines: true,
      gridRows: this.defaultGridRows,
      gridCols: this.defaultGridCols,
      cells: {},
      borderEdges: {},
      merges: {},
      columnWidths: {},
      rowHeights: {},
      hiddenColumns: {},
      hiddenRows: {},
      filteredRows: {},
      rowGroups: [],
      columnGroups: [],
      frozenRows: 0,
      frozenColumns: 0,
      printSettings: cloneWorksheetPrintSettings(DEFAULT_WORKSHEET_PRINT_SETTINGS),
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
      const persistedPrintLimits = {
        rows: normalizeGridDimension(persisted.config?.rows, DEFAULT_ROWS),
        cols: normalizeGridDimension(persisted.config?.cols, DEFAULT_COLS),
      };
      normalizeWorkbookSheetMetadata(
        persisted.sheets as Record<string, Worksheet>,
        persisted.sheetOrder,
        persistedPrintLimits,
      );
      for (const sheet of Object.values(persisted.sheets)) {
        sheet.borderEdges ??= {};
        sheet.merges ??= {};
        sheet.hiddenColumns ??= {};
        sheet.hiddenRows ??= {};
        sheet.filteredRows ??= {};
        sheet.rowGroups ??= [];
        sheet.columnGroups ??= [];
        sheet.printSettings = normalizeWorksheetPrintSettings(
          sheet.printSettings,
          persistedPrintLimits,
        );
        sheet.protection = normalizeWorksheetProtection(
          sheet.protection,
          persistedPrintLimits,
        );
        normalizeSheetCellFormats(sheet as Worksheet);
        this.normalizeSheetConditionalFormats(sheet as Worksheet, {
          functionRegistry: this.formulaFunctionRegistry,
        });
        sheet.dataValidationRules = normalizeDataValidationRules(
          sheet.dataValidationRules,
        );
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
      if (
        this.workbookName
        && hasWorksheetQualifierName(restoredSheets, this.workbookName)
      ) {
        this.workbookName = undefined;
      }
      const restoredNamedRanges: Record<string, NamedRange> = {};
      for (const namedRange of Object.values(persisted.namedRanges ?? {})) {
        const scope = getNamedRangeScope(namedRange);
        if (
          !isValidNamedRangeName(namedRange.name)
          || (!namedRange.referenceError && !restoredSheets[namedRange.sheetId])
          || (scope.kind === "worksheet" && !restoredSheets[scope.sheetId])
        ) continue;
        restoredNamedRanges[getNamedRangeStorageKey(namedRange.name, scope)] = {
          ...namedRange,
          start: { ...namedRange.start },
          end: { ...namedRange.end },
          ...(namedRange.scope?.kind === "worksheet"
            ? { scope: { kind: "worksheet", sheetId: namedRange.scope.sheetId } }
            : namedRange.scope?.kind === "workbook"
              ? { scope: { kind: "workbook" } }
              : {}),
          ...(namedRange.source ? { source: { ...namedRange.source } } : {}),
          ...(namedRange.baseCell ? { baseCell: { ...namedRange.baseCell } } : {}),
        };
      }
      const restoredTables = cloneSpreadsheetTables(persisted.tables);
      const restoredPivotSources = clonePivotSources(persisted.pivotSources);
      const restoredPivotTables = restorePersistedSpreadsheetPivotTables(
        persisted.pivotTables,
      );
      const restoredSheetObjects = cloneSheetObjects(persisted.sheetObjects);
      this.rebuildFormulaPlan({
        sheets: restoredSheets,
        sheetOrder: persisted.sheetOrder,
        namedRanges: restoredNamedRanges,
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
          namedRanges: restoredNamedRanges,
          tables: restoredTables,
          formulaPlan: this.formulaRecalcPlan,
          functionRegistry: this.formulaFunctionRegistry,
          workbookName: this.workbookName,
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
        namedRanges: restoredNamedRanges,
        tables: restoredTables,
        pivotSources: restoredPivotSources,
        pivotTables: restoredPivotTables,
        sheetObjects: restoredSheetObjects,
        config: persisted.config,
      };
    }

    this.customColors = [];
    const id = this.nextSheetId();
    const name = nextDefaultSheetName({}, 1, this.workbookName);
    this.formulaRecalcPlan = createEmptyFormulaRecalcPlan();
    return {
      sheets: { [id]: this.createSheet(id, name) },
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
    if (this.persistence.scheduleSave) {
      this.persistence.scheduleSave(() => this.createPersistedState());
      return;
    }
    this.persistence.save(this.createPersistedState());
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
      workbookName: this.workbookName,
      virtualCellProvider: {
        getCellData: (sheetId, row, col) => (
          this.getPivotGeneratedCellData(sheetId, row, col)
        ),
      },
      resolvePivotData: (request) => this.resolveFormulaPivotData(request),
    });
  }

  private resolveFormulaPivotData(request: FormulaPivotDataRequest): CellValue {
    const sheetId = this.state.sheets[request.pivotTable.sheet]
      ? request.pivotTable.sheet
      : Object.values(this.state.sheets).find(
          (sheet) => sheet.name === request.pivotTable.sheet,
        )?.id;
    if (!sheetId) return new SpreadsheetError(ErrorType.REF);

    const result = this.getPivotTableDataAtCell(
      sheetId,
      request.pivotTable.row,
      request.pivotTable.col,
      {
        dataField: request.dataField,
        items: request.items,
      },
    );
    if (result.ok) return result.value;

    const isFieldError = result.error.code === "unknownField"
      || result.error.code === "ambiguousField"
      || result.error.code === "duplicateField";
    return new SpreadsheetError(
      isFieldError ? ErrorType.VALUE : ErrorType.REF,
      result.error.message,
    );
  }

  getNumericBackend(): NumericBackend {
    return this.numericBackend;
  }

  getLocale(): string | undefined {
    return this.locale;
  }

  getWorkbookName(): string | undefined {
    return this.workbookName;
  }

  setWorkbookName(name: string | null | undefined): boolean {
    const nextName = name?.trim() || undefined;
    if (nextName === this.workbookName) return false;
    if (nextName && hasWorksheetQualifierName(this.state.sheets, nextName)) {
      return false;
    }
    const previousName = this.workbookName;
    this.workbookName = nextName;

    if (previousName && nextName) {
      const previousKey = normalizeNamedRangeKey(previousName);
      const qualifierResolvesToWorksheet = Object.values(this.state.sheets).some(
        (sheet) => normalizeNamedRangeKey(sheet.name) === previousKey,
      );
      if (!qualifierResolvesToWorksheet) {
        this.updateDocument((document) => {
          const rewriteFormula = (formula: string): string => (
            renameNamedRangeQualifierRefsInFormula(
              formula,
              previousName,
              nextName,
              {
                locale: this.locale,
                decimalSeparator: this.decimalSeparator,
                functionRegistry: this.formulaFunctionRegistry,
                shouldRename: ({ name: referencedName }) => Boolean(
                  document.namedRanges[getNamedRangeStorageKey(referencedName)],
                ),
              },
            )
          );

          for (const definedName of Object.values(document.namedRanges)) {
            if (definedName.refersTo) {
              definedName.refersTo = rewriteFormula(definedName.refersTo);
            }
          }

          for (const sheet of Object.values(document.sheets)) {
            for (const cell of Object.values(sheet.cells)) {
              const nextInput = rewriteFormula(cell.input);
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

            for (const rule of sheet.dataValidationRules ?? []) {
              if (rule.condition.kind === "customFormula") {
                rule.condition.formula = rewriteFormula(rule.condition.formula);
              } else if (rule.condition.kind === "number") {
                rule.condition.operand = rewriteFormulaOperand(
                  rule.condition.operand,
                  rewriteFormula,
                );
                if (rule.condition.operand2) {
                  rule.condition.operand2 = rewriteFormulaOperand(
                    rule.condition.operand2,
                    rewriteFormula,
                  );
                }
              }
            }

            if (sheet.conditionalFormats) {
              sheet.conditionalFormats = sheet.conditionalFormats.map((rule) => ({
                ...rule,
                condition: rewriteConditionalFormatConditionFormulas(
                  rule.condition,
                  rewriteFormula,
                ),
              }));
            }
          }

          for (const table of Object.values(document.tables)) {
            for (const column of table.columns) {
              if (column.calculatedFormula) {
                column.calculatedFormula = rewriteFormula(column.calculatedFormula);
              }
              if (column.total?.customFormula) {
                column.total = {
                  ...column.total,
                  customFormula: rewriteFormula(column.total.customFormula),
                };
              }
            }
          }
        }, { formulaPlan: "rebuild", invalidateAllPivotSources: true });
        return true;
      }
    }

    this.rebuildFormulaPlan(this.state);
    this.doRecalc();
    this.notify();
    return true;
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
    }, { formulaPlan: "preserve", invalidateAllPivotSources: true });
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
    }, { formulaPlan: "preserve", invalidateAllPivotSources: true });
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
      this.workbookName,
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
      this.workbookName,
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

  private getOutlineAxisLimit(
    sheet: Worksheet,
    axis: WorksheetOutlineAxis,
  ): number {
    return axis === "row"
      ? normalizeGridDimension(sheet.gridRows, this.state.config.rows)
      : normalizeGridDimension(sheet.gridCols, this.state.config.cols);
  }

  private getOutlineRange(
    sheet: Worksheet,
    axis: WorksheetOutlineAxis,
    start: number,
    count: number,
  ): { start: number; end: number } | null {
    const limit = this.getOutlineAxisLimit(sheet, axis);
    const normalizedCount = Math.floor(count);
    if (
      !Number.isInteger(start)
      || start < 0
      || start >= limit
      || !Number.isFinite(count)
      || normalizedCount < 1
    ) {
      return null;
    }
    const end = Math.min(limit - 1, start + normalizedCount - 1);
    return start === 0 && end === limit - 1 ? null : { start, end };
  }

  private canGroupOutline(
    sheetId: string,
    axis: WorksheetOutlineAxis,
    start: number,
    count: number,
  ): boolean {
    const sheet = this.state.sheets[sheetId];
    if (!sheet) return false;
    const range = this.getOutlineRange(sheet, axis, start, count);
    if (!range) return false;
    return getWorksheetOutlineGroups(sheet, axis).every((group) => (
      canWorksheetOutlineGroupsCoexist(group, range)
    ));
  }

  private groupOutline(
    sheetId: string,
    axis: WorksheetOutlineAxis,
    start: number,
    count: number,
  ): boolean {
    const sheet = this.state.sheets[sheetId];
    const range = sheet ? this.getOutlineRange(sheet, axis, start, count) : null;
    if (!sheet || !range || !this.canGroupOutline(sheetId, axis, start, count)) {
      return false;
    }
    const usedIds = new Set([
      ...(sheet.rowGroups ?? []).map((group) => group.id),
      ...(sheet.columnGroups ?? []).map((group) => group.id),
    ]);
    let suffix = 1;
    let id = `outline-${axis}-${suffix}`;
    while (usedIds.has(id)) {
      suffix += 1;
      id = `outline-${axis}-${suffix}`;
    }
    const nextGroup: WorksheetOutlineGroup = {
      id,
      ...range,
      collapsed: false,
    };

    this.updateDocument((document) => {
      const target = document.sheets[sheetId];
      if (!target) return;
      if (axis === "row") {
        target.rowGroups = sortWorksheetOutlineGroups([
          ...(target.rowGroups ?? []),
          nextGroup,
        ]);
      } else {
        target.columnGroups = sortWorksheetOutlineGroups([
          ...(target.columnGroups ?? []),
          nextGroup,
        ]);
      }
    }, { recalc: false });
    return true;
  }

  private findOutlineGroupForRange(
    sheet: Worksheet,
    axis: WorksheetOutlineAxis,
    start: number,
    count: number,
  ): WorksheetOutlineGroup | null {
    const range = this.getOutlineRange(sheet, axis, start, count);
    if (!range) return null;
    const groups = getWorksheetOutlineGroups(sheet, axis);
    const exact = groups.find((group) => (
      group.start === range.start && group.end === range.end
    ));
    if (exact) return exact;
    const containing = groups
      .filter((group) => group.start <= range.start && group.end >= range.end)
      .sort((left, right) => (
        (left.end - left.start) - (right.end - right.start)
      ));
    if (containing[0]) return containing[0];
    return groups
      .filter((group) => group.start >= range.start && group.end <= range.end)
      .sort((left, right) => (
        (right.end - right.start) - (left.end - left.start)
      ))[0] ?? null;
  }

  private canUngroupOutline(
    sheetId: string,
    axis: WorksheetOutlineAxis,
    start: number,
    count: number,
  ): boolean {
    const sheet = this.state.sheets[sheetId];
    return !!sheet && !!this.findOutlineGroupForRange(sheet, axis, start, count);
  }

  private ungroupOutline(
    sheetId: string,
    axis: WorksheetOutlineAxis,
    start: number,
    count: number,
  ): boolean {
    const sheet = this.state.sheets[sheetId];
    const group = sheet
      ? this.findOutlineGroupForRange(sheet, axis, start, count)
      : null;
    if (!sheet || !group) return false;

    this.updateDocument((document) => {
      const target = document.sheets[sheetId];
      if (!target) return;
      if (axis === "row") {
        target.rowGroups = (target.rowGroups ?? []).filter(
          (candidate) => candidate.id !== group.id,
        );
      } else {
        target.columnGroups = (target.columnGroups ?? []).filter(
          (candidate) => candidate.id !== group.id,
        );
      }
    }, { recalc: axis === "row" && group.collapsed });
    return true;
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
        ? getWorksheetEffectiveHiddenRows(sheet)
        : getWorksheetEffectiveHiddenColumns(sheet);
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
    }, {
      dirtyPivotSourceRanges: [{
        sheetId,
        range: boundsToCellRange(bounds),
      }],
    });
  }

  private cloneSortedCell(cell: CellData): CellData {
    const clone = cloneDocumentCell(cell);
    clone.spill = undefined;
    return clone;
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
        dataOptions?.includeHiddenColumns !== false
        || (
          !sheet.hiddenColumns?.[col]
          && !isWorksheetOutlineIndexHidden(sheet.columnGroups, col)
        )
      ),
      includeRow: (row) => (
        (dataOptions?.includeFilteredRows !== false || !sheet.filteredRows?.[row])
        && (
          dataOptions?.includeHiddenRows !== false
          || (
            !sheet.hiddenRows?.[row]
            && !isWorksheetOutlineIndexHidden(sheet.rowGroups, row)
          )
        )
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
    worksheetId?: string,
  ): ResolvedChartData | null {
    const namedRange = resolveNamedRange(this.state.namedRanges, source.name, worksheetId);
    if (!namedRange || namedRange.referenceError || namedRange.refersTo) return null;
    const options = this.createChartDataResolverOptions(namedRange.sheetId, dataOptions);
    return options ? resolveNamedRangeChartData(source, namedRange, options) : null;
  }

  private resolvePivotTableResultChartData(
    source: Extract<ChartDataSource, { kind: "pivotTableResult" }>,
    dataOptions: ChartDataOptions | undefined,
  ): ResolvedChartData | null {
    const state = this.pivotOrchestrator.getResultState(source.pivotTableId);
    if (!state?.region) return null;
    const options = this.createChartDataResolverOptions(
      state.region.sheetId,
      dataOptions,
    );
    return options
      ? resolvePivotTableResultChartData(source, state.region.range, options)
      : null;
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
    const series = chart.pivotChart
      ? sourceSeries.map((source, sourceIndex) => {
          const spec = chart.series?.find((candidate) => (
            candidate.sourceIndex === sourceIndex
            && !candidate.valuesSource
            && !candidate.xValuesSource
            && !candidate.bubbleSizeSource
            && !candidate.nameSource
          ));
          const legacyStyle = chart.seriesStyles?.[sourceIndex];
          const color = spec?.color
            ?? spec?.style?.color
            ?? spec?.style?.fill?.color
            ?? spec?.style?.line?.color
            ?? legacyStyle?.color
            ?? legacyStyle?.fill?.color
            ?? legacyStyle?.line?.color;
          return {
            ...source,
            ...(spec?.axisGroup ? { axisGroup: spec.axisGroup } : {}),
            ...(spec?.chartType ? { chartType: spec.chartType } : {}),
            ...(color ? { color } : {}),
            ...(spec?.name ? { name: spec.name } : {}),
          };
        })
      : chart.series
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
    if (
      !chart.pivotChart
      && chart.categorySource
      && this.state.sheets[chart.categorySource.sheetId]
    ) {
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

  private getPivotMemberDisplayOptions(): {
    dateOrderPreference: DateOrderPreference;
    decimalSeparator: string;
    locale: string | undefined;
    thousandsSeparator: string;
  } {
    return {
      dateOrderPreference: this.dateOrderPreference,
      decimalSeparator: this.decimalSeparator,
      locale: this.locale,
      thousandsSeparator: this.thousandsSeparator,
    };
  }

  private isValidPivotChartConfiguration(
    current: SheetObject,
    chart: ChartSheetObjectSpec,
  ): boolean {
    if (current.kind !== "chart") return false;
    const source = chart.source;
    if (!source || source.kind !== "pivotTableResult" || chart.categorySource) {
      return false;
    }
    const currentSource = current.chart?.source;
    if (
      current.chart?.pivotChart
      && (
        currentSource?.kind !== "pivotTableResult"
        || currentSource.pivotTableId !== source.pivotTableId
        || currentSource.orientation !== source.orientation
      )
    ) {
      return false;
    }
    if (!chart.series) return true;
    const series = chart.series;
    return series.every((item, index) => (
      item.sourceIndex !== undefined
      && (index === 0 || item.sourceIndex > series[index - 1]!.sourceIndex!)
      && !item.valuesSource
      && !item.xValuesSource
      && !item.bubbleSizeSource
      && !item.nameSource
    ));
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

  private isValidConditionalFormatPivotScope(
    sheetId: string,
    scope: ConditionalFormatPivotScope,
  ): boolean {
    const pivotTable = this.pivotOrchestrator.get(scope.pivotTableId);
    return pivotTable?.sheetId === sheetId
      && pivotTable.definition.measures.some((measure) => (
        measure.id === scope.measureId
      ));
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

  private nextDataValidationId(): string {
    this.dataValidationCounter += 1;
    return `dv-${this.dataValidationCounter}`;
  }

  private syncDataValidationCounter(): void {
    let maxId = 0;
    for (const sheet of Object.values(this.state.sheets)) {
      for (const rule of sheet.dataValidationRules ?? []) {
        const match = rule.id.match(/^dv-(\d+)$/);
        if (!match) continue;
        maxId = Math.max(maxId, Number.parseInt(match[1]!, 10));
      }
    }
    this.dataValidationCounter = Math.max(this.dataValidationCounter, maxId);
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

  private getPivotSlicerFieldMembers(
    pivotTableId: string,
    fieldId: string,
  ): {
    fieldKind: PivotSourceFieldKind;
    fieldName: string;
    members: Array<{ count: number; key: string; value: CellValue }>;
  } | null {
    const state = this.pivotOrchestrator.getResultState(pivotTableId);
    const field = state?.sourceFields?.find((candidate) => (
      candidate.id === fieldId
      && !candidate.dateGrouping
      && !candidate.numericGrouping
      && !candidate.manualGrouping
    ));
    if (!field || !state?.sourceMembers) return null;

    return {
      fieldKind: field.kind ?? "blank",
      fieldName: field.name,
      members: state.sourceMembers
        .filter((member) => member.fieldId === fieldId)
        .map((member) => ({
          count: member.count,
          key: createPivotCellValueKey(member.value, this.numericBackend),
          value: clonePivotCellValue(member.value),
        })),
    };
  }

  private withPivotSlicerFilter(
    definition: PivotDefinition,
    object: Extract<SheetObject, { kind: "slicer" }>,
    selectedMemberKeys: readonly string[] | undefined,
    members: readonly { key: string; value: CellValue }[],
  ): PivotDefinition {
    const filters = definition.filters.filter((filter) => (
      filter.kind !== "slicerItems" || filter.slicerId !== object.id
    ));
    if (!selectedMemberKeys) return { ...definition, filters };

    const selectedKeySet = new Set(selectedMemberKeys);
    const filter: PivotSlicerItemFilter = {
      id: `pivot-slicer-filter:${object.id}`,
      kind: "slicerItems",
      slicerId: object.id,
      fieldId: object.slicer.fieldId,
      mode: "include",
      items: members
        .filter((member) => selectedKeySet.has(member.key))
        .map((member) => clonePivotCellValue(member.value)),
    };
    return {
      ...definition,
      filters: [...filters, filter],
    };
  }

  private withConnectedPivotSlicerFilters(
    pivotTable: SpreadsheetPivotTable,
    definition: PivotDefinition,
  ): PivotDefinition {
    let filters: PivotFilter[] = definition.filters.filter((filter) => (
      filter.kind !== "slicerItems"
    ));
    const slicers = Object.values(this.state.sheetObjects)
      .filter((object): object is Extract<SheetObject, { kind: "slicer" }> => (
        object.kind === "slicer"
        && object.slicer.sourceId === pivotTable.sourceId
        && object.slicer.pivotTableIds.includes(pivotTable.id)
      ))
      .sort((left, right) => left.id.localeCompare(right.id));

    for (const slicer of slicers) {
      const selectedMemberKeys = slicer.slicer.selectedMemberKeys;
      if (!selectedMemberKeys) continue;
      const sourceMembers = this.getPivotSlicerFieldMembers(
        pivotTable.id,
        slicer.slicer.fieldId,
      );
      const selectedKeySet = new Set(selectedMemberKeys);
      let items = sourceMembers?.members
        .filter((member) => selectedKeySet.has(member.key))
        .map((member) => clonePivotCellValue(member.value));
      if (items?.length !== selectedMemberKeys.length) {
        const current = pivotTable.definition.filters.find(
          (filter): filter is PivotSlicerItemFilter => (
            filter.kind === "slicerItems" && filter.slicerId === slicer.id
          ),
        );
        items = current?.items.map(clonePivotCellValue);
      }
      if (!items || items.length === 0) continue;
      filters = [
        ...filters,
        {
          id: `pivot-slicer-filter:${slicer.id}`,
          kind: "slicerItems",
          slicerId: slicer.id,
          fieldId: slicer.slicer.fieldId,
          mode: "include",
          items,
        },
      ];
    }
    return { ...definition, filters };
  }
}

function stringArraysEqual(
  left: readonly string[] | undefined,
  right: readonly string[] | undefined,
): boolean {
  if (!left || !right) return left === right;
  return left.length === right.length
    && left.every((key, index) => key === right[index]);
}

function isCurrentPivotSlicerMutationTarget(
  current: SheetObject | undefined,
  expected: Extract<SheetObject, { kind: "slicer" }>,
): current is Extract<SheetObject, { kind: "slicer" }> {
  return Boolean(
    current
    && current.kind === "slicer"
    && current.id === expected.id
    && current.sheetId === expected.sheetId
    && current.slicer.sourceId === expected.slicer.sourceId
    && current.slicer.fieldId === expected.slicer.fieldId
    && current.slicer.presentation === expected.slicer.presentation
    && stringArraysEqual(
      [...current.slicer.pivotTableIds].sort((left, right) => left.localeCompare(right)),
      [...expected.slicer.pivotTableIds].sort((left, right) => left.localeCompare(right)),
    )
  );
}

function isPivotTimelineLevel(value: unknown): value is PivotTimelineLevel {
  return value === "year"
    || value === "quarter"
    || value === "month"
    || value === "day";
}

function isPivotTimelineFieldKind(kind: PivotSourceFieldKind): boolean {
  return kind === "date" || kind === "date-time";
}

function isPivotSlicerConnectionCompatible(
  sourceMembers: { fieldKind: PivotSourceFieldKind } | null,
  presentation: PivotSlicerSheetObjectSpec["presentation"],
): boolean {
  return Boolean(
    sourceMembers
    && (
      presentation !== "timeline"
      || isPivotTimelineFieldKind(sourceMembers.fieldKind)
    ),
  );
}
