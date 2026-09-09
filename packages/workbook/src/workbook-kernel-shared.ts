import { type BorderStyle, type CellCoord, type CellData, type CellFormat, type CellHyperlink, type CellRange, type CellSource, type CellValue, type ChartDataSource, type ChartCellReference, type ChartRangeReference, type ChartSheetObjectSpec, type ChartType, type ConditionalFormatRule, type DataValidationListSource, type DataValidationComparisonOperator, type DataValidationOperand, type DataValidationNumericMode, type DataValidationPresentation, type DataValidationMessage, type DataValidationInvalidBehavior, type NamedRange, type PivotSlicerSheetObjectSpec, type PivotTimelineLevel, type SelectionRange, type SheetObject, type SpreadsheetTable, type SpreadsheetTableColumn, type SpreadsheetTableTotalFunction, type Worksheet } from "@msheet/core/types";
import { normalizeBounds, type RectBounds } from "@msheet/core/bounds";
import { colToLetter } from "@msheet/core/cell-address";
import { DEFAULT_COLS, DEFAULT_ROWS } from "@msheet/core/spreadsheet-defaults";
import { normalizeWorksheetOutlineGroups } from "@msheet/core/worksheet-outline";
import { getPreparedCellInput, PREPARED_CELL_INPUT_KIND, type PreparedCellInputBatch } from "./prepared-cell-input";
import { cloneCellFormat } from "@msheet/core/cell-format";
import { normalizeDocumentColor } from "@msheet/core/document-colors";
import { type FormulaFunctionPack } from "@msheet/formula/function-pack";
import { type BorderEdgeOwner } from "@msheet/core/borders";
import { normalizeNamedRangeKey } from "@msheet/core/named-ranges";
import { type SheetObjectAnchorInput } from "@msheet/core/sheet-objects";
import { normalizeChartSpec } from "@msheet/core/charts";
import { type PivotComputationExecutor, type PivotRefreshError, type PivotSource, type PivotSourceFieldKind, type PivotSourceId, type PivotTableId, type PersistedSpreadsheetPivotTableV6 } from "./pivot";
import { type NumericBackend } from "@msheet/core/numeric";
import { type DateOrderPreference } from "@msheet/core/temporal";
import { type FormulaLanguageSetting } from "@msheet/formula/formula-locale";
import { type DataValidationSourceError } from "./data-validation";
import { cloneCellCommentThread } from "./threaded-comments";
import type {
  WorkbookCellInputMutation,
  WorkbookCellTransferPayload,
  WorkbookCellTransferWriteOptions,
} from "./cell-transfer";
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
  /**
   * Constructs the unpublished runtime from an owned, format-neutral document.
   * The input is cloned during construction and is never retained by reference.
   */
  initialDocument?: WorkbookDocument;
  persistence?: PersistenceAdapter | null;
  /**
   * Reports subscriber failures without aborting a committed workbook command.
   * Every subscriber is still invoked, even if this reporter throws.
   * Hosts own logging; omitting this callback leaves reporting disabled.
   */
  onListenerError?: (error: unknown) => void;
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

export function normalizeWorkbookSheetMetadata(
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

export function normalizeGridDimension(value: number | undefined, fallback: number): number {
  if (typeof value !== "number" || !Number.isFinite(value)) return fallback;
  return Math.max(1, Math.floor(value));
}

export function cloneCellHyperlink(hyperlink: CellHyperlink): CellHyperlink {
  if (hyperlink.kind === "namedRange" && hyperlink.scope) return {...hyperlink, scope: {...hyperlink.scope}};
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

export function applyCellContentWriteMetadata(
  cell: CellData,
  previous: CellData | undefined,
  write: CellContentWriteBase,
): CellData {
  const hyperlink = write.hyperlink === undefined
    ? previous?.hyperlink
    : write.hyperlink;
  if (hyperlink) cell.hyperlink = cloneCellHyperlink(hyperlink);

  const note = write.note === undefined
    ? previous?.note
    : write.note;
  if (note) cell.note = { ...note };

  const commentThread = write.commentThread === undefined
    ? previous?.commentThread
    : write.commentThread;
  if (commentThread) cell.commentThread = cloneCellCommentThread(commentThread);

  return cell;
}

export interface ParseCellInputOptions {
  format?: CellFormat | undefined;
  formulaMode?: "user" | "canonical";
}

export interface CellWriteBase {
  sheetId: string;
  row: number;
  col: number;
}

export interface CellContentWriteBase extends CellWriteBase {
  /** Omitted preserves the destination link; null explicitly clears it. */
  hyperlink?: CellHyperlink | null;
  /** Omitted preserves the destination note; null explicitly clears it. */
  note?: CellData["note"] | null;
  /** Omitted preserves the destination thread; null explicitly clears it. */
  commentThread?: CellData["commentThread"] | null;
}

export type CellWrite =
  | (CellContentWriteBase & {
      kind: "input";
      input: string;
      format?: CellFormat | undefined;
      formulaMode?: "user" | "canonical";
      /** Optional policy-driven semantics for generated inputs. */
      mutation?: WorkbookCellInputMutation;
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
      /** Canonical full-bundle transfer owned and applied by Workbook. */
      kind: "transfer";
      payload: WorkbookCellTransferPayload;
    } & WorkbookCellTransferWriteOptions)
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

export type CellValueInputFallback = NonNullable<Extract<CellWrite, { kind: "value-input" }>["fallback"]>;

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

export interface PivotComputationTaskHandle {
  cancel(): void;
  result: Promise<unknown>;
}

export interface WriteCellsOptions {
  recalc?: boolean;
  formulaPlan?: "preserve" | "rebuild";
  reapplyFilters?: boolean;
  /** Internal/advanced batching hook used when a larger atomic command owns refresh. */
  refreshAutomaticPivotSources?: boolean;
}

export interface PivotProtectedCellError {
  code: "protectedPivotTableRegion";
  message: string;
  pivotTableId: PivotTableId;
  sheetId: string;
  coord: CellCoord;
  range: CellRange;
}

export interface SpillProtectedCellError {
  code: "spillChildDestination";
  message: string;
  sheetId: string;
  coord: CellCoord;
  anchor: CellCoord;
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

/**
 * A contiguous range transaction was rejected before any workbook state was
 * published. Reference-owner guards use specific codes so hosts can present a
 * useful reason without having to understand the owner implementation.
 */
export interface WorkbookReferenceMoveError {
  code:
    | "missingSourceSheet"
    | "missingTargetSheet"
    | "invalidMoveInput"
    | "invalidPlacementInput"
    | "foreignSource"
    | "staleSource"
    | "invalidSourceRange"
    | "invalidTargetRange"
    | "pivotRefreshRequired"
    | "tableIntersection"
    | "rangeFilterIntersection"
    | "mergeIntersection"
    | "partialReferenceIntersection"
    | "nameScopeConflict"
    | "sourceIntersectsInsertLane"
    | "insertShiftConflict"
    | "invalidTargetWrite"
    | "invalidTargetMetadata";
  message: string;
  /** Present only when the guard identifies one concrete cell. */
  coord?: CellCoord;
  owner?: {
    kind:
      | "table"
      | "rangeFilter"
      | "merge"
      | "pivotSource"
      | "namedRange"
      | "partialReference";
    sheetId: string;
    id?: string;
  };
}

declare const WORKBOOK_RUNTIME_IDENTITY: unique symbol;

/**
 * Process-local identity for one Workbook runtime.
 *
 * The value is intentionally an opaque object reference. Same-runtime clones
 * can retain it, while JSON/structured clones cannot manufacture an equal
 * identity accidentally.
 */
export interface WorkbookRuntimeIdentity {
  readonly [WORKBOOK_RUNTIME_IDENTITY]: true;
}

export function getDefaultNumericDataValidationFeedback(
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
      error: PivotProtectedCellError | SpillProtectedCellError | DataValidationError;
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

export interface DocumentMutationOptions extends WriteCellsOptions {
  dirtyFormulaRoots?: Iterable<string>;
  dirtyPivotSourceCells?: Iterable<string>;
  dirtyPivotSourceRanges?: readonly {
    sheetId: string;
    range: CellRange;
  }[];
  dirtyPivotSourceTableIds?: Iterable<string>;
  invalidateAllPivotSources?: boolean;
  /** Rebuild Pivot runtime state before the command is published. */
  rebuildPivotResults?: boolean;
  refreshAutomaticPivotSources?: boolean;
}

export const MIN_BULK_CELL_WRITE_COUNT = 64;
export const MAX_BATCH_PARSE_CACHE_SIZE = 16_384;
export const MAX_TRIM_WHITESPACE_CELLS = 100_000;

export interface RowStructuralTableOverride {
  tableId: string;
  bounds: RectBounds;
}

export interface ColumnStructuralTableOverride {
  tableId: string;
  bounds: RectBounds;
}

export type RowStructuralEditKind = "insert" | "delete";

export interface TableBodyRowMetrics {
  bounds: RectBounds;
  bodyStartRow: number;
  bodyRowCount: number;
}

export interface TableColumnRename {
  oldName: string;
  newName: string;
}

export interface DeletedTableColumnInvalidation {
  tableId: string;
  /** Ephemeral record path used by structural-edit planning when durable IDs collide. */
  tableStorageKey?: string;
  tableName: string;
  columnNames: string[];
  tableDeleted?: boolean;
}

export interface TableAutoExpansionCellEdit {
  sheetId: string;
  coord: CellCoord;
}

export interface TableAutoExpansionCandidate {
  table: SpreadsheetTable;
  direction: "row" | "column";
  index: number;
}

export interface TableAutoExpansionPlan {
  table: SpreadsheetTable;
  originalBounds: RectBounds;
  rowIndexes: Set<number>;
  columnIndexes: Set<number>;
}

export interface TableCalculatedColumnCellEdit {
  sheetId: string;
  coord: CellCoord;
  kind: "formula" | "nonFormula";
}

export function boundsToCellRange(bounds: RectBounds, sheet?: string): CellRange {
  return {
    start: { ...bounds.topLeft },
    end: { ...bounds.bottomRight },
    ...(sheet ? { sheet } : {}),
  };
}

export const TABLE_TOTAL_LABEL = "Total";

export const TABLE_TOTAL_SUBTOTAL_FUNCTIONS: Partial<Record<SpreadsheetTableTotalFunction, number>> = {
  average: 101,
  count: 103,
  countNums: 102,
  max: 104,
  min: 105,
  stdDev: 107,
  sum: 109,
  var: 110,
};

export function formatA1Cell(row: number, col: number): string {
  return `${colToLetter(col)}${row + 1}`;
}

export function formatA1Range(bounds: RectBounds): string {
  const start = formatA1Cell(bounds.topLeft.row, bounds.topLeft.col);
  const end = formatA1Cell(bounds.bottomRight.row, bounds.bottomRight.col);
  return start === end ? start : `${start}:${end}`;
}

export function parseCellCoordKey(key: string): CellCoord | null {
  const match = /^(0|[1-9]\d*),(0|[1-9]\d*)$/.exec(key);
  if (!match) return null;
  const row = Number(match[1]);
  const col = Number(match[2]);
  return Number.isSafeInteger(row) && Number.isSafeInteger(col)
    ? { row, col }
    : null;
}

export function boundsContainCoord(bounds: RectBounds, coord: CellCoord): boolean {
  return (
    coord.row >= bounds.topLeft.row
    && coord.row <= bounds.bottomRight.row
    && coord.col >= bounds.topLeft.col
    && coord.col <= bounds.bottomRight.col
  );
}

export function createPreparedLiteralCellData(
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

export function formatStructuredReferenceColumn(columnName: string): string | null {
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

export function cloneTableColumnTotal(
  total: SpreadsheetTableColumn["total"],
): SpreadsheetTableColumn["total"] {
  return total
    ? {
        function: total.function,
        ...(total.customFormula ? { customFormula: total.customFormula } : {}),
      }
    : undefined;
}

export function cloneCalculatedFormulaOverrides(
  overrides: SpreadsheetTableColumn["calculatedFormulaOverrides"],
): SpreadsheetTableColumn["calculatedFormulaOverrides"] {
  return overrides && Object.keys(overrides).length > 0
    ? { ...overrides }
    : undefined;
}

export function withCalculatedFormulaOverrides(
  overrides: SpreadsheetTableColumn["calculatedFormulaOverrides"],
): Partial<Pick<SpreadsheetTableColumn, "calculatedFormulaOverrides">> {
  const cloned = cloneCalculatedFormulaOverrides(overrides);
  return cloned ? { calculatedFormulaOverrides: cloned } : {};
}

export function renameNamedRangeFormulaOperand<T>(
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

export function renameNamedRangeInConditionalFormatCondition(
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
    case "iconSet":
      renamed.thresholds = renamed.thresholds.map((threshold) => typeof threshold.value !== "number"
        ? { ...threshold, value: renameNamedRangeFormulaOperand(threshold.value, rewriteFormula) }
        : threshold) as typeof renamed.thresholds;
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

export function remapChartCellReference(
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

export function remapChartRangeReference(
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

export function remapCopiedChartSpec(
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
    if (source.kind === "namedRange" && source.scope?.kind === "worksheet") return {...source,
      scope: {...source.scope, sheetId: source.scope.sheetId === sourceSheetId ? copiedSheetId : source.scope.sheetId}};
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

export function nextCopyName(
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

export function nextDefaultSheetName(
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

export function hasWorksheetQualifierName(
  sheets: Readonly<Record<string, Worksheet>>,
  qualifier: string,
): boolean {
  const qualifierKey = normalizeNamedRangeKey(qualifier);
  return Object.values(sheets).some(
    (sheet) => normalizeNamedRangeKey(sheet.name) === qualifierKey,
  );
}

export function intersectBounds(a: RectBounds, b: RectBounds): RectBounds | null {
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

export function subtractBounds(source: RectBounds, cut: RectBounds): RectBounds[] {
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

export function subtractConditionalFormatRange(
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

export interface SheetBorderEdgePatch extends BorderEdgePatch {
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


export function stringArraysEqual(
  left: readonly string[] | undefined,
  right: readonly string[] | undefined,
): boolean {
  if (!left || !right) return left === right;
  return left.length === right.length
    && left.every((key, index) => key === right[index]);
}

export function isCurrentPivotSlicerMutationTarget(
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

export function isPivotTimelineLevel(value: unknown): value is PivotTimelineLevel {
  return value === "year"
    || value === "quarter"
    || value === "month"
    || value === "day";
}

export function isPivotTimelineFieldKind(kind: PivotSourceFieldKind): boolean {
  return kind === "date" || kind === "date-time";
}

export function isPivotSlicerConnectionCompatible(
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
export { type BorderStyle, type CellCoord, type CellData, type CellFormat, type CellHyperlink, type CellRange, type CellSource, type CellValue, type ChartDataSource, type ChartDataOptions, type ChartCellReference, type ChartRangeReference, type ChartSheetObjectSpec, type ChartType, type ConditionalFormatRule, type ConditionalFormatPivotScope, type DataValidationListSource, type DataValidationComparisonOperator, type DataValidationOperand, type DataValidationNumericMode, type DataValidationPresentation, type DataValidationMessage, type DataValidationRule, type DataValidationInvalidBehavior, type NamedRange, type NamedRangeScope, type PivotSlicerSheetObjectSpec, type PivotTimelineLevel, type ResolvedChartData, type ResolvedChartSeries, type SelectionRange, type SheetObject, type SheetObjectAnchor, type SpreadsheetTable, type SpreadsheetTableColumn, type SpreadsheetTableFilter, type SpreadsheetTableStyleOptions, type SpreadsheetTableTotalFunction, type Worksheet, type WorksheetColorTarget, type WorksheetOutlineAxis, type WorksheetOutlineGroup, type WorksheetPrintSettings, type WorksheetProtection, type WorksheetVisibility } from "@msheet/core/types";
export { areBoundsEqual, boundsToRegion, doBoundsIntersect, normalizeBounds, type RectBounds } from "@msheet/core/bounds";
export { cellKey, colToLetter } from "@msheet/core/cell-address";
export { coalesceSelectionRanges } from "@msheet/core/selection";
export { ErrorType, SpreadsheetError, isError } from "@msheet/core/errors";
export { DEFAULT_COLS, DEFAULT_ROWS, MIN_ROW_HEIGHT } from "@msheet/core/spreadsheet-defaults";
export { parseTemporalInput } from "@msheet/core/temporal";
export { canWorksheetOutlineGroupsCoexist, cloneWorksheetOutlineGroups, getWorksheetEffectiveHiddenColumns, getWorksheetEffectiveHiddenRows, getWorksheetOutlineGroupLevel, getWorksheetOutlineGroups, isWorksheetOutlineIndexHidden, normalizeWorksheetOutlineGroups, sortWorksheetOutlineGroups } from "@msheet/core/worksheet-outline";
export { type SpreadsheetDocumentState } from "./document-state";
export { cloneFormulaRecalcPlan, createEmptyFormulaRecalcPlan, createCellDataFromInput, type FormulaRecalcPlan, parseInput, recalculate, rebuildFormulaRecalcPlan, syncFormulaRecalcPlanCell } from "./recalc";
export { type CellRangeSnapshot, type DocumentSnapshot, cloneDocument, cloneDocumentCell, cloneWorksheet } from "./document-snapshot";
export { createOwnedPreparedCellInputBatch, createOwnedPreparedCellInputCommand, getPreparedCellInput, PREPARED_CELL_INPUT_KIND, type PreparedCellInputBatch } from "./prepared-cell-input";
export { cloneFilterCriterion, cloneWorksheetFilter, evaluateWorksheetFilterRegions, getCellColorValue, getWorksheetFilterRegionsForSheet, getWorksheetFilterValueKey, normalizeWorksheetColor, worksheetFilterCriteriaEqual } from "@msheet/core/worksheet-filters";
export { cloneCellFormat, mergeCellFormats, normalizeSheetCellFormats } from "@msheet/core/cell-format";
export { normalizeConditionalFormatRule, normalizeConditionalFormatRules, normalizeSheetConditionalFormats, type ConditionalFormatNormalizationOptions, type ConditionalFormatRuleInput } from "@msheet/conditional-formatting";
export { normalizeDocumentColor, normalizeDocumentCustomColors, rememberDocumentCustomColor } from "@msheet/core/document-colors";
export { createFormulaFunctionRegistry, FormulaFunctionRegistry, buildCommittedCellInput, canonicalizeFormulaInput, getFormulaExpression, invalidateSheetRefsInFormula, invalidateTableColumnRefsInFormula, isFormulaInput, refreshCommittedCellInput, renameNamedRangeQualifierRefsInFormula, renameNamedRangeRefsInFormula, renameTableColumnRefsInFormula, renameSheetRefsInFormula, renameTableRefsInFormula } from "@msheet/formula-language";
export { parse as parseFormula } from "@msheet/formula/parser";
export { tokenize as tokenizeFormula } from "@msheet/formula/tokenizer";
export { type FormulaFunctionPack } from "@msheet/formula/function-pack";
export { type FormulaPivotDataRequest } from "@msheet/formula/eval-context";
export { createBorderStyle, getOwnerCellForBorderEdge, normalizeBorderEdge, parseBorderEdgeKey, withBorderEdgeContribution, type BorderEdgeOwner } from "@msheet/core/borders";
export { createNamedRange, getNamedRangeScope, getNamedRangeStorageKey, isValidNamedRangeName, normalizeNamedRangeKey, resolveNamedRange, type DefinedNameFormulaInput } from "@msheet/core/named-ranges";
export { cloneSpreadsheetTables, createSpreadsheetTableColumnNames, createSpreadsheetTableColumns, doSpreadsheetTableRangesOverlap, findSpreadsheetTableByName, getSpreadsheetTableBounds, getSpreadsheetTableColumnDataBodyBounds, getSpreadsheetTableDataBodyBounds, getSpreadsheetTableFilterBounds, getSpreadsheetTableTotalRowIndex, isValidSpreadsheetTableName, normalizeSpreadsheetTableBounds, normalizeSpreadsheetTableNameKey, normalizeSpreadsheetTableStyleOptions } from "@msheet/core/tables";
export { cloneSheetObject, cloneSheetObjects, normalizeSheetObjectAnchor, type SheetObjectAnchorInput } from "@msheet/core/sheet-objects";
export { cloneChartDataSource, normalizeChartDataSource, normalizeChartSpec } from "@msheet/core/charts";
export { applyStructuralEditToWorkbook, type StructuralEdit } from "./structural";
export { resolveChartCellLabel, resolveChartCellsIncludedIndexes, resolveChartRangeIncludedIndexes, resolveChartRangeLabels, resolveChartRangeValues, resolveNamedRangeChartData, resolvePivotTableResultChartData, resolveRangeChartData, resolveTableChartData, type ResolveRangeChartDataOptions } from "./chart-data-resolver";
export { clonePivotSource, clonePivotSources, clonePivotDefinition, cloneSpreadsheetPivotTable, createPersistedSpreadsheetPivotTables, createPivotGeneratedRegion, restorePersistedSpreadsheetPivotTables, resolvePivotSource as resolvePivotSourceData, synchronousPivotComputationExecutor, type CreatePivotTableInput, type PivotComputationExecutor, type PivotDataQuery, type PivotDataQueryResult, type PivotDrillThroughResult, type PivotDefinition, type PivotFilter, type PivotRangeSource, type PivotRefreshError, type PivotRefreshPolicy, type PivotSlicerItemFilter, type PivotSource, type PivotSourceFieldKind, type PivotSourceId, type PivotSourceUpdateResult, type PivotTableDestination, type PivotTableId, type PivotTableRefreshResult, type PivotTableRefreshAllResult, type PivotTableRefreshAllTask, type PivotTableRefreshTask, type PivotTableResultState, type PivotTableResultWindow, type PivotTableResultWindowQuery, type PersistedSpreadsheetPivotTableV6, type ResolvedPivotSource, type SpreadsheetPivotTable } from "./pivot";
export { clonePivotCellValue, createPivotCellValueKey } from "./pivot/value";
export { resolvePivotChartData } from "./pivot/pivot-chart-data";
export { PivotTableOrchestrator, type PivotGeneratedCellMatch, type PivotSourceDirtiness } from "./pivot/orchestrator";
export { isPivotPlacementError } from "./pivot/placement";
export { type NumericBackend } from "@msheet/core/numeric";
export { isNumericValue, numberBackend, numericToApproxNumber, parseNumericInputWithSeparators } from "@msheet/core/numeric";
export { type DateOrderPreference } from "@msheet/core/temporal";
export { type SpreadsheetSettings } from "./settings";
export { normalizeCurrencySetting, normalizeLocaleSetting, normalizeSeparatorSetting } from "./settings";
export { canMergeBounds, ensureSheetMerges, expandBoundsToMergedRegions, findIntersectingMerges, getMergeTargets, getMergeInfo as lookupMergeInfo, resolveMergeAnchor, type MergeCommandResult, type MergeInfo, type MergeSelectionMode } from "@msheet/core/merges";
export { type FormulaLanguageSetting } from "@msheet/formula/formula-locale";
export { normalizeFunctionLanguageSetting, resolveFormulaLocale } from "@msheet/formula/formula-locale";
export { type WorksheetFilter, type WorksheetFilterCriterion, type WorksheetFilterSort, type WorksheetFilterTarget } from "@msheet/core/types";
export { rewriteFormulaReferencesForMove, translateFormulaReferences } from "@msheet/formula-language";
export { resolveSpreadsheetGoToTarget, type SpreadsheetGoToResult } from "./go-to";
export { findNextSpreadsheetCell, findSpreadsheetCells, type SpreadsheetFindMatch, type SpreadsheetFindNextResult, type SpreadsheetFindOptions } from "./find";
export { findWorksheetCellsByKind, findWorksheetVisibleCells, getWorksheetCurrentRegion, getWorksheetCurrentRegionWithinCellLimit, getWorksheetLastUsedCell, getWorksheetUsedRange, type SpreadsheetSpecialCellOptions, type SpreadsheetSpecialCellKind, type WorksheetCurrentRegionWithinCellLimitResult } from "./regions";
export {
  createWorkbookFillPlan,
  createWorkbookRangeFillMetadataPlan,
  type WorkbookFillOptions,
  type WorkbookRangeFillMetadataPlan,
} from "./fill";
export {
  rewriteConditionalFormatConditionFormulas,
  rewriteFormulaOperand,
} from "./conditional-format-formulas";
export { cloneWorksheetPrintSettings, DEFAULT_WORKSHEET_PRINT_SETTINGS, normalizeWorksheetPrintSettings } from "./print-settings";
export { cloneWorksheetProtection, normalizeWorksheetProtection } from "./protection";
export { getDataValidationRuleForCoord, isValidDataValidationLiteralOperandValue, normalizeDataValidationRule, normalizeDataValidationRules, resolveDataValidationSource, rewriteDataValidationConditionFormulas, validateDataValidationInput, subtractDataValidationRuleRanges, type DataValidationCheckResult, type DataValidationSourceError, type DataValidationSourceResolution, type DataValidationRuleInput } from "./data-validation";
export { evaluateDataValidationCustomFormula, evaluateDataValidationNumericOperand, normalizeDataValidationFormulaOperandInput } from "./data-validation-formula";
