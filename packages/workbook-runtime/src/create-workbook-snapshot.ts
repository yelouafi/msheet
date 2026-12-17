import type {WorkbookFilterTarget} from "./commands";
import {resolveSnapshotRegions, resolveFilterReapplyTarget} from "./prepare-filter-snapshot";
import {checkFilterProtection, tableHasAutoFilter} from "./features/filter-protection";
import {readSheetFilteredRows} from "./read-sheet-filtered-rows";
import {readFindMatchReplaceBlock} from "./read-find-match-replace-block";
import {readCellLayoutFacts} from "./read-cell-layout-facts";
import {WHOLE_AXIS_END} from "@msheet/core/cell-address";
import {readRuleFormulaRuns, type WorkbookRuleFormulaRunsQuery} from "./read-rule-formula-runs";
import {readAxisFormatRuns, type WorkbookAxisFormatRun} from "./read-axis-format-runs";
import {WORKSHEET_ZOOM_DEFAULT, resolveWorksheetDefaultRowHeight} from "@msheet/core/spreadsheet-defaults";
import {OFFICE_COLOR_THEME, type ColorTheme, type ColorSpec} from "@msheet/core/colors";
import {resolveBorder} from "./model/resolved-format";
import type {CellFormat, ResolvedCellFormat, ResolvedBorder} from "@msheet/core/types";
import {normalizeBounds} from "@msheet/core/bounds";
import {checkSortProtection} from "./features/sort-protection";
import {readVolatileDependentFormulas} from "./read-volatile-dependent-formulas";
import {readDefinedNameFormula} from "./read-defined-name-formula";
import type {WorkbookPreparationScheduler} from "./preparation-scheduler";
import {createNonBlankCellFilter, type WorkbookNonBlankCellFilter} from "./nonblank-cell-filter";
import {readPivotSelectedMembers} from "./read-pivot-selected-members";
import {readPivotSelectionRanges, type WorkbookPivotSelectionTarget} from "./read-pivot-selection";
import {readPivotMemberControls} from "./read-pivot-member-controls";
import {readPivotFieldHeaders} from "./read-pivot-field-headers";
import {localizeFormulaInput} from "@msheet/formula-language";
import {readPivotDetails, type WorkbookPivotDetails} from "./read-pivot-details";
import type {WorksheetCopyOrigins} from "./internal/worksheet-copy-origins";
import {readEnvironmentNumeric} from "./formula-environment";
import {readCandidateEditorInput} from "./read-candidate-editor-input";
import {readDefinedNameValue, type WorkbookDefinedNameValue} from "./read-defined-name-value";
import type {NamedRangeScope} from "@msheet/core/types";
import {readPivotMembers, type WorkbookPivotMembers} from "./read-pivot-members";
import {readPivotSource, type WorkbookPivotSourceReadModel, type WorkbookPivotSourceInput} from "./read-pivot-source";
import {readChartSeriesDefinitions, type WorkbookChartSeriesDefinitions} from "./read-chart-series-definitions";
import {readPivotReports, type WorkbookPivotReport} from "./read-pivot-reports";
import {readPivotEditor, type WorkbookPivotEditorData} from "./read-pivot-editor";
import {readValidationListFormulaAt} from "./create-rule-cell-list-reader";
import {readDataValidation} from "./read-data-validation";
import {readConditionalFormatFormulaInput, readConditionalFormatPivotScope, type ConditionalFormatPivotScopeQuery} from "./read-conditional-format-editor";
import { readFindReplacements, type WorkbookReplacementOptions, type WorkbookFindReplacement } from "./read-find-replacements";
import {captureRangeCopySource, captureCopyRanges, type RangeCaptureOptions, type WorkbookRangeCopySource} from "./range-copy-source";
import { readFormulaAssist, type WorkbookFormulaAssist } from "./read-formula-assist";
import { readPivotFormulaReference } from "./read-pivot-formula-reference";
import { readPivotCellStyles } from "./read-pivot-cell-styles";
import { readFindReplaceTargets, type WorkbookFindReplaceTargets, readFindCells, type WorkbookFindOptions, type WorkbookFindMatch } from "./read-find-cells";
import { readSpecialCellRanges, type WorkbookSpecialCellKind, type WorkbookSpecialCellOptions } from "./read-special-cell-ranges";
import { readNonBlankCells } from "./read-nonblank-cells";
import { readVisibleRanges } from "./read-visible-ranges";
import { readUsedRange } from "./read-used-range";
import { readCurrentRegion, CurrentRegionCellLimitError } from "./read-current-region";
import {validateCellMergeRange} from "./features/cell-merge-plan";
import { readWorkbookMergeOptions, type WorkbookMergeOptions } from "./read-workbook-merge";
import { readWorkbookChartData } from "./read-workbook-chart-data";
import type { WorkbookChartData, WorkbookChartProjection } from "./model/chart-read";
import { readReferenceCells, type WorkbookReferenceArea, type WorkbookReferenceCells } from "./read-reference-cells";
import { resolveStaticNamedReference, type StaticNamedReference } from "./features/static-named-reference";
import type { WorkbookCellSnapshot } from "./model/reference-read";
import type { SheetObject } from "./model/chart";
import { readSlicerMembers, type SlicerMembersSnapshot } from "./features/slicer-members";
import type { CellCoord, CellRange, NamedRange, Worksheet } from "@msheet/core/types";
import type { AuthoredTable as SpreadsheetTable } from "./model/workbook";
import { readFormulaReferences, type WorkbookFormulaReferences } from "./read-formula-references";
import { readCandidateCell, readCandidateDomainCell } from "./features/candidate-cell";
import { createSnapshotFormatReader } from "./create-candidate-format-reader";
import { exportWorkbookDocument, planExportWorkbookDocument } from "./export-workbook-document";
import {markCommittedWorkbookDocument} from "./internal/committed-document";
import type { WorkbookDocument } from "./workbook-document";
import { type FormulaFunctionRegistryReadView } from "@msheet/formula-language";
import { ownData, type Immutable } from "./internal/owned-data";
import type { Version } from "./internal/version-store";
import { createWeakValueCache } from "./internal/weak-value-cache";
import { CalculationLimitError, createCalculationBudget, createUnmeteredBudget, type CalculationLimits } from "./model/calculation-limits";
import { storeDomainData } from "./model/domain-data";
import type { AuthoredRangeFilter, WorkbookSettings, WorkbookState } from "./model/workbook";

export type WorkbookObjectSnapshot = Immutable<SheetObject>;

export type { WorkbookCellSnapshot } from "./model/reference-read";
export interface WorkbookCellFormatSnapshot {
  /** Inherited font defaults compose beneath concrete structured presentation. */
  readonly textColorSource?: "default";
  /** Derived filter classification, independent of presentation provenance. */
  readonly textColorAutomatic: boolean;
  readonly format?: Immutable<ResolvedCellFormat>;
  /** Content suppressed by table presentation (for example a hidden header). */
  readonly hidden: boolean;
}
export interface WorkbookCellLayoutFact {
  readonly row: number;
  readonly col: number;
  readonly hasValue: boolean;
  readonly align?: CellFormat["align"];
}
export interface WorkbookCellEntry {
  readonly row: number;
  readonly col: number;
  readonly cell: WorkbookCellSnapshot;
}
export interface WorkbookCellFormatEntry extends WorkbookCellFormatSnapshot {
  readonly row: number;
  readonly col: number;
}
export interface WorkbookSheetSnapshot {
  readonly id: string;
  readonly name: string;
  readonly rows: number;
  readonly columns: number;
  readonly visibility: "visible" | "hidden";
}
/** Durable worksheet metadata and committed filter visibility. Deliberately
 * excludes cell storage, calculation indexes and feature preparation state. */
export type WorkbookSheetDetails = WorkbookSheetSnapshot & Immutable<Pick<Worksheet,
  "borderEdges" | "merges" | "columnWidths" | "rowHeights" | "printSettings" | "protection"
  | "conditionalFormats" | "dataValidationRules">> & {
  readonly defaultRowHeight: number;
  readonly showGridlines: boolean;
  readonly showZeros: boolean;
  readonly zoom: number;
  readonly tabColor: string | null;
  readonly frozenRows: number;
  readonly frozenColumns: number;
  readonly hiddenRows: Readonly<Record<number, boolean>>;
  readonly hiddenColumns: Readonly<Record<number, boolean>>;
  readonly filteredRows: Readonly<Record<number, boolean>>;
  readonly rowGroups: Immutable<NonNullable<Worksheet["rowGroups"]>>;
  readonly columnGroups: Immutable<NonNullable<Worksheet["columnGroups"]>>;
  readonly filters: Immutable<Record<string, AuthoredRangeFilter>>;
};
export interface WorkbookSnapshot {
  /** Stable across commits changing only history-exempt sheet presentation fields.
   * Semantic caches may use this key; geometry must use the full snapshot. */
  readonly contentIdentity: object;
  /** Whether this captured environment resolves a registered formula function. */
  isFormulaFunction(name: string): boolean;
  /** Cell formulas in the committed volatile dependency closure, in sheet/row/column order. */
  volatileDependentFormulas(): readonly {readonly sheetId: string; readonly row: number; readonly col: number}[];
  /** Localize canonical formula text with this version's settings and registry. */
  localizeFormula(input: string): string;
  /** Immediate numeric runs above and left; one shared budget for both scans. */
  adjacentNumericRanges(sheetId: string, cell: Readonly<CellCoord>): Readonly<{column: Immutable<CellRange> | null; row: Immutable<CellRange> | null}>;
  /** Reference-list formula instantiated at a cell, using retained bindings when present. */
  validationListFormulaAt(sheetId: string, ruleId: string, cell: Readonly<CellCoord>): string | null;
  dataValidation(sheetId: string, cell: Readonly<CellCoord>): ReturnType<typeof readDataValidation>;
  ruleFormulaRuns(query: WorkbookRuleFormulaRunsQuery): ReturnType<typeof readRuleFormulaRuns>;
  conditionalFormatFormulaInput(input: string, source?: "authored" | "draft"): ReturnType<typeof readConditionalFormatFormulaInput>;
  conditionalFormatPivotScope(query: ConditionalFormatPivotScopeQuery): ReturnType<typeof readConditionalFormatPivotScope>;
  formulaReferences(sheetId: string, cell: Readonly<CellCoord>, input: string): WorkbookFormulaReferences;
  cellEditorInput(sheetId: string, cell: Readonly<CellCoord>): string;
  pivotFormulaReference(sheetId: string, cell: Readonly<CellCoord>, editingSheetId: string): string | null;
  pivotMemberControls(sheetId: string, range: Immutable<CellRange>): ReturnType<typeof readPivotMemberControls>;
  pivotFieldHeaders(sheetId: string, range: Immutable<CellRange>): ReturnType<typeof readPivotFieldHeaders>;
  pivotCellStyles(sheetId: string, range: Immutable<CellRange>): ReturnType<typeof readPivotCellStyles>;
  formulaAssist(sheetId: string, cell: Readonly<CellCoord>, input: string, cursor: number): WorkbookFormulaAssist;
  findReplacements(options: WorkbookReplacementOptions): readonly WorkbookFindReplacement[];
  findMatchReplaceBlock(match: Pick<WorkbookFindMatch, "sheetId" | "row" | "col">): "pivot" | "protected" | undefined;
  findReplaceTargets(options: WorkbookFindOptions): WorkbookFindReplaceTargets;
  findCells(options: WorkbookFindOptions): readonly WorkbookFindMatch[];
  /** Owned format-neutral data for host persistence and adapters. */
  document(): Immutable<WorkbookDocument>;
  /** File-proportional reads without calculation-cost limits. This narrow
   * capability performs no formula evaluation; interactive reads stay bounded. */
  serializationReadModel(): WorkbookSerializationReadModel;
  /** Materialize this retained version, allowing the host to yield between batches. */
  documentAsync(schedule: WorkbookPreparationScheduler): Promise<Immutable<WorkbookDocument>>;
  readonly revision: number;
  readonly sheets: readonly WorkbookSheetSnapshot[];
  readonly settings: Immutable<WorkbookSettings>;
  readonly customColors: readonly string[];
  readonly colorTheme: ColorTheme;
  /** Raw source font0 color, separate from any explicit cell override. */
  readonly defaultTextColor: ColorSpec | undefined;
  readonly tables: Immutable<Record<string, SpreadsheetTable>>;
  readonly namedRanges: Immutable<Record<string, NamedRange>>;
  /** Retained report identities and result ranges without serializing the workbook. */
  canShowPivotDetails(sheetId: string, cell: Readonly<CellCoord>): boolean;
  pivotDetails(sheetId: string, cell: Readonly<CellCoord>): WorkbookPivotDetails;
  pivotReports(): readonly WorkbookPivotReport[];
  /** Authored report/source and retained inspector metadata; never refreshes. */
  pivotMembers(pivotId: string, fieldId: string, scope?: "effective" | "source"): WorkbookPivotMembers | null;
  pivotSelectedMembers(pivotId: string, ranges: readonly Immutable<CellRange>[]): ReturnType<typeof readPivotSelectedMembers>;
  pivotSelectionRanges(pivotId: string, target: WorkbookPivotSelectionTarget): readonly Immutable<CellRange>[];
  pivotEditor(pivotId: string): WorkbookPivotEditorData | null;
  pivotSource(source: Immutable<WorkbookPivotSourceInput>): WorkbookPivotSourceReadModel;
  /** Rectangles and qualified absolute reference expressions only. Computed or
   * relative names return an explicit unresolved result; no cell evaluation. */
  /** Exact stored name identity, evaluated at this caller on the retained version. */
  definedNameValue(key: string, sheetId: string, cell: Readonly<CellCoord>): WorkbookDefinedNameValue | null;
  /** Exact formula and its reference worksheet at a caller, without evaluation.
   * Missing names and static range definitions return null. */
  definedNameFormula(key: string, sheetId: string, cell: Readonly<CellCoord>): ReturnType<typeof readDefinedNameFormula>;
  staticNamedReference(sheetId: string, name: string, scope?: Immutable<NamedRangeScope>): Immutable<StaticNamedReference>;
  /** Owned object metadata from this version; no renderer geometry is derived. */
  object(objectId: string): WorkbookObjectSnapshot | undefined;
  /** Semantic chart data from this version; null for missing/non-chart/unresolved objects. */
  chartSeriesDefinitions(objectId: string): Immutable<WorkbookChartSeriesDefinitions> | null;
  chartData(objectId: string, projection?: WorkbookChartProjection): Immutable<WorkbookChartData> | null;
  /** Members of the first connected report's retained source, in source order. */
  slicerMembers(objectId: string): Immutable<SlicerMembersSnapshot> | undefined;
  /** Worksheet objects in stacking order, with identity as a stable tie-breaker. */
  objects(sheetId: string): readonly WorkbookObjectSnapshot[];
  sheet(sheetId: string): WorkbookSheetDetails;
  /** Contiguous data region bounded by blank rows/columns; one shared read budget. */
  specialCellRanges(sheetId: string, ranges: readonly Immutable<CellRange>[], kind: WorkbookSpecialCellKind, options?: WorkbookSpecialCellOptions): readonly Immutable<CellRange>[];
  visibleRanges(sheetId: string, ranges: readonly Immutable<CellRange>[]): readonly Immutable<CellRange>[];
  usedRange(sheetId: string, within?: Immutable<CellRange>): Immutable<CellRange> | null;
  currentRegion(sheetId: string, coord: Readonly<CellCoord>): Immutable<CellRange> | null;
  /** Stop discovery as soon as the enclosing area exceeds the caller's limit.
   * A truncated rectangle is diagnostic only, never a complete source. */
  currentRegionWithinCellLimit(sheetId: string, coord: Readonly<CellCoord>, maxCells: number): {
    readonly range: Immutable<CellRange> | null; readonly exceededCellLimit: false;
  } | {
    readonly range: null; readonly exceededCellLimit: true; readonly partialRange: Immutable<CellRange>;
  };
  /** Durable report identity only when the range exactly covers its retained result. */
  pivotResultForRange(sheetId: string, range: Immutable<CellRange>): {readonly kind: "pivotTableResult"; readonly pivotTableId: string} | null;
  /** Authored availability only; execution can still reject with calculationLimit
   * because evaluating the filter's current values has a separate cost. */
  filterReapplyStatus(target: WorkbookFilterTarget): "available" | "noFilter" | "noCriteria" | "worksheetProtected";
  /** Protection only: other sort guards are checked when executing the command.
   * One bounded authored-cell scan, including blanks and filtered-out rows. */
  sortProtection(sheetId: string, range: Immutable<CellRange>): "allowed" | "worksheetProtected" | "calculationLimit";
  /** Merge eligibility and explicit covered-data disposition for a local range. */
  mergeOptions(sheetId: string, range: Immutable<CellRange>): Immutable<WorkbookMergeOptions>;
  /** Authored/table/conditional styling evaluated against this version. */
  resolvedBorders(sheetId: string): Readonly<Record<string, Immutable<ResolvedBorder>>>;
  /** Authored R1 base plus generated number format/indent, before table/CF/colors. */
  authoredFormat(sheetId: string, coord: Readonly<CellCoord>): Immutable<CellFormat> | undefined;
  format(sheetId: string, coord: Readonly<CellCoord>): WorkbookCellFormatSnapshot;
  /** Sparse authored axis inheritance, excluding record formats and conditional fills. */
  axisFormatRuns(sheetId: string, ranges: readonly Immutable<CellRange>[], maxRuns: number): {
    readonly runs: readonly WorkbookAxisFormatRun[]; readonly exceeded: boolean;
  };
  /** Dense row-major formatting for a local inclusive rectangle, including
   * blank cells. Evaluation caches and a shared budget live only for this read. */
  formats(sheetId: string, range: Immutable<CellRange>): readonly WorkbookCellFormatEntry[];
  /** Authored and calculated/generated content; effective styling is a separate read. */
  /** Repeated reads from this snapshot preserve retained cell-view identity. */
  cell(sheetId: string, coord: Readonly<CellCoord>): WorkbookCellSnapshot | undefined;
  /** Immutable in-process rich-copy capture from this retained snapshot. */
  captureRange(sheetId: string, range: Immutable<CellRange>, options?: RangeCaptureOptions): WorkbookRangeCopySource;
  captureCopyRanges(sheetId: string, ranges: readonly Immutable<CellRange>[]): readonly WorkbookRangeCopySource[];
  /** Row-major nonempty cells in a local inclusive rectangle. Bounds may be
   * reversed. Work is bounded by the requested area, including blank cells. */
  cells(sheetId: string, range: Immutable<CellRange>): readonly WorkbookCellEntry[];
  /** Sparse primitive facts for authored, calculated and generated records.
   * Alignment is record-authored; unrecorded generated-region blanks are omitted.
   * Frozen row-major output; region area uses the same limits as cells(). */
  cellLayoutFacts(sheetId: string, range: Immutable<CellRange>): readonly WorkbookCellLayoutFact[];
  /** Row-major cells with non-null values in the union of local ranges. Sparse
   * authored, calculated and generated layers share one bounded read budget. */
  nonBlankCells(sheetId: string, ranges: readonly Immutable<CellRange>[], maxCells?: number, filter?: WorkbookNonBlankCellFilter): readonly WorkbookCellEntry[];
  /** Dense reads preserving exact area order, boundaries, and blank positions. */
  referenceCells(areas: readonly WorkbookReferenceArea[]): readonly Immutable<WorkbookReferenceCells>[];
}

export type WorkbookSerializationReadModel = Pick<WorkbookSnapshot,
  "document" | "sheets" | "cell" | "nonBlankCells" | "ruleFormulaRuns" |
  "definedNameFormula" | "staticNamedReference" | "chartSeriesDefinitions" | "isFormulaFunction">;

/** Content-derived caches never depend on history-exempt presentation fields. */
function createSnapshotContent(state: Immutable<WorkbookState>, registry: FormulaFunctionRegistryReadView, limits: CalculationLimits) {
  const borderViews = new Map<string, Readonly<Record<string, Immutable<ResolvedBorder>>>>();
  // Share repeated toolbar queries without retaining unbounded navigation history.
  const mergeInspections = new Map<string, Immutable<WorkbookMergeOptions>>();
  const currentRegions = new Map<string, Readonly<CellRange> | null>();
  const withFormatReader = createSnapshotFormatReader(state, registry, limits);
  const cellViews = new Map<string, ReturnType<typeof createWeakValueCache<string, WorkbookCellSnapshot>>>();
  return {identity: Object.freeze({}), borderViews, mergeInspections, currentRegions, withFormatReader, cellViews};
}
const snapshotContents = new WeakMap<WorkbookSnapshot, ReturnType<typeof createSnapshotContent>>();

/** Read authority over one captured version; cache ownership stays private. */
export function createWorkbookSnapshot(version: Version<WorkbookState>, limits: CalculationLimits, registry: FormulaFunctionRegistryReadView, copyOrigins?: WorksheetCopyOrigins, committed = false, serialization = false, previousContent?: WorkbookSnapshot): WorkbookSnapshot {
  const {state, revision} = version;
  const readBudget = () => serialization ? createUnmeteredBudget() : createCalculationBudget(limits);
  // Chart definition reads materialize retained vectors, never evaluate formulas.
  const traversalLimits = serialization ? {...limits, maxArrayCells: Number.MAX_SAFE_INTEGER} : limits;
  const sheetViews = new Map<string, WorkbookSheetDetails>();
  const content = (previousContent ? snapshotContents.get(previousContent) : undefined) ?? createSnapshotContent(state, registry, limits);
  const {borderViews, mergeInspections, currentRegions, withFormatReader, cellViews} = content;
  function requireSheet(sheetId: string) {
    if (!Object.hasOwn(state.document.sheets, sheetId)) throw new RangeError("Snapshot worksheet does not exist.");
    return state.document.sheets[sheetId];
  }
  function validateCoordinate(sheetId: string, coord: Readonly<CellCoord>) {
    const sheet = requireSheet(sheetId);
    if (!coord || ![coord.row, coord.col].every(value => Number.isSafeInteger(value) && value >= 0)
      || coord.row >= sheet.gridRows || coord.col >= sheet.gridCols) throw new RangeError("Snapshot cell is outside the worksheet.");
    return sheet;
  }
  function prepareRegionRead(sheetId: string, range: Immutable<CellRange>) {
    if (!range || range.sheet !== undefined) throw new RangeError("Snapshot range must be local to its worksheet.");
    const sheet = validateCoordinate(sheetId, range.start);
    validateCoordinate(sheetId, range.end);
    const top = Math.min(range.start.row, range.end.row), bottom = Math.max(range.start.row, range.end.row);
    const left = Math.min(range.start.col, range.end.col), right = Math.max(range.start.col, range.end.col);
    const height = bottom - top + 1, width = right - left + 1;
    if (height > limits.maxArrayCells / width) throw new CalculationLimitError("maxArrayCells");
    const area = height * width, budget = createCalculationBudget(limits);
    if (area > budget.remaining("maxCellReads")) throw new CalculationLimitError("maxCellReads");
    budget.charge("maxMaterializedCells", area);
    return {sheet, top, bottom, left, right, budget};
  }
  const sheets = ownData(state.document.sheetOrder.map(id => {
    const sheet = state.document.sheets[id];
    return {id, name: sheet.name, rows: sheet.gridRows, columns: sheet.gridCols, visibility: sheet.visibility ?? "visible"};
  }));
  const snapshot: WorkbookSnapshot = Object.freeze({revision, sheets, contentIdentity: content.identity,
    isFormulaFunction: (name: string) => registry.resolveFunctionId(name) !== null,
    volatileDependentFormulas() {
      return readVolatileDependentFormulas(state);
    },
    localizeFormula(input: string) {
      if (typeof input !== "string") throw new TypeError("Expected canonical formula text.");
      createCalculationBudget(limits).charge("maxExpressionSteps", input.length);
      return localizeFormulaInput(input, {...state.document.settings, functionRegistry: registry});
    },
    adjacentNumericRanges(sheetId: string, cell: Readonly<CellCoord>) {
      const sheet = validateCoordinate(sheetId, cell), budget = createCalculationBudget(limits);
      const source = {cells: sheet.cells, calculated: state.calculation.cells[sheetId] ?? null, generated: state.calculation.generated[sheetId]};
      const scan = (vertical: boolean): CellRange | null => {
        const end = {row: cell.row - (vertical ? 1 : 0), col: cell.col - (vertical ? 0 : 1)};
        let start: CellCoord | null = null;
        for (let row = end.row, col = end.col; row >= 0 && col >= 0; row -= vertical ? 1 : 0, col -= vertical ? 0 : 1) {
          const value = readCandidateDomainCell(source, row, col, budget)?.value;
          if (typeof value !== "object" || value === null || !("kind" in value) || value.kind !== "number") break;
          start = {row, col};
        }
        return start ? {start, end} : null;
      };
      return ownData({column: scan(true), row: scan(false)});
    },
    captureRange: (sheetId: string, range: Immutable<CellRange>, options?: RangeCaptureOptions) => captureRangeCopySource(state, sheetId, range, createCalculationBudget(limits), copyOrigins?.get(sheetId), options),
    captureCopyRanges: (sheetId: string, ranges: readonly Immutable<CellRange>[]) => captureCopyRanges(state, sheetId, ranges, () => createCalculationBudget(limits), copyOrigins?.get(sheetId)),
    dataValidation(sheetId: string, cell: Readonly<CellCoord>) {
      validateCoordinate(sheetId, cell);
      return readDataValidation(state, sheetId, cell, registry, limits, createCalculationBudget(limits));
    },
    validationListFormulaAt(sheetId: string, ruleId: string, cell: Readonly<CellCoord>) {
      validateCoordinate(sheetId, cell);
      return readValidationListFormulaAt(state, sheetId, ruleId, cell, registry, createCalculationBudget(limits));
    },
    ruleFormulaRuns(query: WorkbookRuleFormulaRunsQuery) {
      return readRuleFormulaRuns(state, query, registry, readBudget());
    },
    conditionalFormatFormulaInput(input: string, source?: "authored" | "draft") {
      return readConditionalFormatFormulaInput(state, input, registry, createCalculationBudget(limits), source);
    },
    conditionalFormatPivotScope(query: ConditionalFormatPivotScopeQuery) {
      if ("cell" in query) validateCoordinate(query.sheetId, query.cell);
      return readConditionalFormatPivotScope(state, query, createCalculationBudget(limits));
    },
    pivotSelectedMembers(pivotId: string, ranges: readonly Immutable<CellRange>[]) {
      const report = Object.hasOwn(state.document.pivotTables, pivotId) ? state.document.pivotTables[pivotId] : null;
      if (!report) return null;
      const budget = createCalculationBudget(limits);
      for (const range of ranges) {
        budget.charge("maxCellReads", 1);
        if (!range || range.sheet !== undefined) throw new RangeError("Snapshot range must be local to its worksheet.");
        validateCoordinate(report.sheetId, range.start); validateCoordinate(report.sheetId, range.end);
      }
      return readPivotSelectedMembers(state, pivotId, ranges, budget);
    },
    pivotSelectionRanges: (pivotId: string, target: WorkbookPivotSelectionTarget) => readPivotSelectionRanges(state, pivotId, target, createCalculationBudget(limits)),
    pivotMemberControls(sheetId: string, range: Immutable<CellRange>) {
      if (!range || range.sheet !== undefined) throw new RangeError("Snapshot range must be local to its worksheet.");
      validateCoordinate(sheetId, range.start); validateCoordinate(sheetId, range.end);
      return readPivotMemberControls(state, sheetId, range, createCalculationBudget(limits));
    },
    pivotFieldHeaders(sheetId: string, range: Immutable<CellRange>) {
      if (!range || range.sheet !== undefined) throw new RangeError("Snapshot range must be local to its worksheet.");
      validateCoordinate(sheetId, range.start); validateCoordinate(sheetId, range.end);
      return readPivotFieldHeaders(state, sheetId, range, createCalculationBudget(limits));
    },
    pivotCellStyles(sheetId: string, range: Immutable<CellRange>) {
      if (!range || range.sheet !== undefined) throw new RangeError("Snapshot range must be local to its worksheet.");
      validateCoordinate(sheetId, range.start); validateCoordinate(sheetId, range.end);
      return readPivotCellStyles(state, sheetId, range, createCalculationBudget(limits));
    },
    pivotFormulaReference(sheetId: string, cell: Readonly<CellCoord>, editingSheetId: string) {
      validateCoordinate(sheetId, cell); requireSheet(editingSheetId);
      return readPivotFormulaReference(state, registry, sheetId, cell, editingSheetId, createCalculationBudget(limits));
    },
    cellEditorInput: (sheetId: string, coord: Readonly<CellCoord>) => {
      validateCoordinate(sheetId, coord);
      return readCandidateEditorInput(state, sheetId, coord.row, coord.col, registry, createCalculationBudget(limits));
    },
    formulaAssist: (sheetId: string, cell: Readonly<CellCoord>, input: string, cursor: number) => readFormulaAssist(state, registry, sheetId, cell, input, cursor, createCalculationBudget(limits)),
    formulaReferences: (sheetId: string, cell: Readonly<CellCoord>, input: string) => readFormulaReferences(state, registry, sheetId, cell, input, createCalculationBudget(limits)),
    findReplacements: (options: WorkbookReplacementOptions) => readFindReplacements(state, options, registry, createCalculationBudget(limits)),
    findMatchReplaceBlock: (match: Pick<WorkbookFindMatch, "sheetId" | "row" | "col">) => readFindMatchReplaceBlock(state, match, createCalculationBudget(limits)),
    findReplaceTargets: (options: WorkbookFindOptions) => readFindReplaceTargets(state, options, registry, createCalculationBudget(limits)),
    findCells: (options: WorkbookFindOptions) => readFindCells(state, options, registry, createCalculationBudget(limits)),
    pivotResultForRange(sheetId: string, range: Immutable<CellRange>) {
      if (!range || range.sheet !== undefined) throw new RangeError("Snapshot range must be local to its worksheet.");
      validateCoordinate(sheetId, range.start); validateCoordinate(sheetId, range.end);
      const top = Math.min(range.start.row, range.end.row), bottom = Math.max(range.start.row, range.end.row);
      const left = Math.min(range.start.col, range.end.col), right = Math.max(range.start.col, range.end.col);
      const budget = createCalculationBudget(limits);
      for (const id in state.document.pivotTables) {
        if (!Object.hasOwn(state.document.pivotTables, id)) continue;
        budget.charge("maxCellReads", 1);
        const pivot = state.document.pivotTables[id], layout = state.calculation.pivots[id]?.layout;
        if (pivot.sheetId === sheetId && layout?.width && layout.height && pivot.anchor.row === top && pivot.anchor.col === left
          && top + layout.height - 1 === bottom && left + layout.width - 1 === right)
          return Object.freeze({kind: "pivotTableResult" as const, pivotTableId: id});
      }
      return null;
    },
    specialCellRanges(sheetId: string, ranges: readonly Immutable<CellRange>[], kind: WorkbookSpecialCellKind, options?: WorkbookSpecialCellOptions) {
      const sheet = requireSheet(sheetId), budget = createCalculationBudget(limits);
      for (const range of ranges) {
        budget.charge("maxExpressionSteps", 1);
        if (!range || range.sheet !== undefined) throw new RangeError("Snapshot range must be local to its worksheet.");
        validateCoordinate(sheetId, range.start); validateCoordinate(sheetId, range.end);
      }
      return readSpecialCellRanges({cells: sheet.cells, calculated: state.calculation.cells[sheetId] ?? null,
        generated: state.calculation.generated[sheetId]}, sheet.dataValidationRules ?? [], ranges, kind, options, budget,
        {rows: sheet.gridRows, cols: sheet.gridCols});
    },
    visibleRanges(sheetId: string, ranges: readonly Immutable<CellRange>[]) {
      const sheet = requireSheet(sheetId), budget = createCalculationBudget(limits);
      for (const range of ranges) {
        budget.charge("maxExpressionSteps", 1);
        if (!range || range.sheet !== undefined) throw new RangeError("Snapshot range must be local to its worksheet.");
        validateCoordinate(sheetId, range.start); validateCoordinate(sheetId, range.end);
      }
      return readVisibleRanges({...sheet, filteredRows: readSheetFilteredRows(state.document, sheetId)}, ranges, budget);
    },
    usedRange(sheetId: string, within?: Immutable<CellRange>) {
      const sheet = requireSheet(sheetId);
      if (within !== undefined) {
        if (!within || within.sheet !== undefined) throw new RangeError("Snapshot range must be local to its worksheet.");
        for (const coord of [within.start, within.end]) for (const axis of ["row", "col"] as const)
          if (!coord || !Number.isSafeInteger(coord[axis]) || coord[axis] < 0 || coord[axis] > WHOLE_AXIS_END[axis])
            throw new RangeError("Snapshot range is outside worksheet bounds.");
      }
      return readUsedRange(sheet, {cells: sheet.cells, calculated: state.calculation.cells[sheetId] ?? null,
        generated: state.calculation.generated[sheetId]}, createCalculationBudget(limits), within);
    },
    currentRegion(sheetId: string, coord: Readonly<CellCoord>) {
      const sheet = validateCoordinate(sheetId, coord);
      const key = JSON.stringify([sheetId, coord.row, coord.col]);
      if (currentRegions.has(key)) return currentRegions.get(key)!;
      const range = readCurrentRegion({cells: sheet.cells, calculated: state.calculation.cells[sheetId] ?? null,
        generated: state.calculation.generated[sheetId]}, coord, {rows: sheet.gridRows, cols: sheet.gridCols}, createCalculationBudget(limits));
      if (currentRegions.size >= 64) currentRegions.delete(currentRegions.keys().next().value!);
      currentRegions.set(key, range);
      return range;
    },
    currentRegionWithinCellLimit(sheetId: string, coord: Readonly<CellCoord>, maxCells: number) {
      const sheet = validateCoordinate(sheetId, coord);
      if (!Number.isSafeInteger(maxCells) || maxCells < 1) throw new TypeError("Expected a positive current-region cell limit.");
      try {
        const range = readCurrentRegion({cells: sheet.cells, calculated: state.calculation.cells[sheetId] ?? null,
          generated: state.calculation.generated[sheetId]}, coord, {rows: sheet.gridRows, cols: sheet.gridCols}, createCalculationBudget(limits), maxCells);
        return Object.freeze({range, exceededCellLimit: false as const});
      } catch (error) {
        if (error instanceof CurrentRegionCellLimitError)
          return Object.freeze({range: null, exceededCellLimit: true as const, partialRange: error.partialRange});
        throw error;
      }
    },
    filterReapplyStatus(target: WorkbookFilterTarget) {
      const resolved = resolveFilterReapplyTarget(state.document, target);
      if (!resolved) return "noFilter";
      const {sheet, current, table} = resolved;
      // A containing table owns the UI target even when it has only dropdowns.
      if (table && !table.filter) return "noCriteria";
      if (checkFilterProtection(sheet.protection, "criteria", table ? tableHasAutoFilter(table) : !!current)) return "worksheetProtected";
      return resolveSnapshotRegions(table ? {table} : {range: current!}, createUnmeteredBudget()).length ? "available" : "noCriteria";
    },
    sortProtection(sheetId: string, range: Immutable<CellRange>) {
      const sheet = requireSheet(sheetId);
      if (!range || range.sheet !== undefined) throw new RangeError("Snapshot range must be local to its worksheet.");
      validateCoordinate(sheetId, range.start); validateCoordinate(sheetId, range.end);
      try {
        return checkSortProtection(sheet.protection, sheet.cells, normalizeBounds(range), createCalculationBudget(limits), sheet)
          ? "worksheetProtected" : "allowed";
      } catch (error) {
        if (error instanceof CalculationLimitError) return "calculationLimit";
        throw error;
      }
    },
    mergeOptions(sheetId: string, range: Immutable<CellRange>) {
      const sheet = requireSheet(sheetId);
      const bounds = validateCellMergeRange(range, {rows: sheet.gridRows, cols: sheet.gridCols});
      const key = JSON.stringify([sheetId, bounds.topLeft.row, bounds.topLeft.col, bounds.bottomRight.row, bounds.bottomRight.col]);
      const cached = mergeInspections.get(key);
      if (cached) return cached;
      const result = readWorkbookMergeOptions(state, sheetId, range, createCalculationBudget(limits));
      if (mergeInspections.size >= 64) mergeInspections.delete(mergeInspections.keys().next().value!);
      mergeInspections.set(key, result);
      return result;
    },
    serializationReadModel() {
      const view = createWorkbookSnapshot(version, limits, registry, copyOrigins, committed, true);
      return Object.freeze({document: view.document, sheets: view.sheets, cell: view.cell,
        nonBlankCells: view.nonBlankCells, ruleFormulaRuns: view.ruleFormulaRuns,
        definedNameFormula: view.definedNameFormula, staticNamedReference: view.staticNamedReference,
        chartSeriesDefinitions: view.chartSeriesDefinitions, isFormulaFunction: view.isFormulaFunction});
    },
    document: () => {
      const document = exportWorkbookDocument(state, createUnmeteredBudget());
      return committed ? markCommittedWorkbookDocument(document) : document;
    },
    async documentAsync(schedule: WorkbookPreparationScheduler) {
      const plan = planExportWorkbookDocument(state, createUnmeteredBudget());
      try {
        let step = plan.next();
        while (!step.done) {await schedule(); step = plan.next();}
        return committed ? markCommittedWorkbookDocument(step.value) : step.value;
      } finally {plan.return(undefined as never);}
    },
    settings: state.document.settings, customColors: state.document.customColors, colorTheme: state.document.colorTheme ?? OFFICE_COLOR_THEME,
    defaultTextColor: state.document.defaultTextColor,
    tables: state.document.tables, namedRanges: state.document.namedRanges,
    canShowPivotDetails(sheetId: string, cell: Readonly<CellCoord>) {
      validateCoordinate(sheetId, cell);
      return readPivotDetails(state, sheetId, cell, createCalculationBudget(limits), readEnvironmentNumeric(registry), true) === true;
    },
    pivotDetails(sheetId: string, cell: Readonly<CellCoord>) {
      validateCoordinate(sheetId, cell);
      return readPivotDetails(state, sheetId, cell, createCalculationBudget(limits), readEnvironmentNumeric(registry), false);
    },
    pivotReports: () => readPivotReports(state, createCalculationBudget(limits)),
    pivotSource: (source: Immutable<WorkbookPivotSourceInput>) => readPivotSource(state, source, createCalculationBudget(limits)),
    pivotMembers: (pivotId: string, fieldId: string, scope?: "effective" | "source") => readPivotMembers(state, pivotId, fieldId, createCalculationBudget(limits), scope, readEnvironmentNumeric(registry)),
    pivotEditor: (pivotId: string) => readPivotEditor(state, pivotId, createCalculationBudget(limits)),
    definedNameValue(key: string, sheetId: string, cell: Readonly<CellCoord>) {
      validateCoordinate(sheetId, cell);
      return readDefinedNameValue(state, key, sheetId, cell, registry, limits, createCalculationBudget(limits));
    },
    definedNameFormula(key: string, sheetId: string, cell: Readonly<CellCoord>) {
      validateCoordinate(sheetId, cell);
      return readDefinedNameFormula(state, key, sheetId, cell, registry, readBudget());
    },
    staticNamedReference(sheetId: string, name: string, scope?: Immutable<NamedRangeScope>) {
      return resolveStaticNamedReference(state.document.namedRanges, state.document.sheets, sheetId, name, readBudget(), undefined, null, scope);
    },
    object(objectId: string): WorkbookObjectSnapshot | undefined {
      if (typeof objectId !== "string") throw new TypeError("Expected a sheet object identity.");
      return Object.hasOwn(state.document.sheetObjects, objectId) ? state.document.sheetObjects[objectId] : undefined;
    },
    chartSeriesDefinitions(objectId: string) {
      if (typeof objectId !== "string" || !objectId) throw new TypeError("Expected a chart identity.");
      const object = Object.hasOwn(state.document.sheetObjects, objectId) ? state.document.sheetObjects[objectId] : undefined;
      if (object?.kind !== "chart") return null;
      return readChartSeriesDefinitions(state, object.sheetId, object.chart ?? {}, traversalLimits, readBudget());
    },
    chartData(objectId: string, projection: WorkbookChartProjection = "visible"): Immutable<WorkbookChartData> | null {
      if (typeof objectId !== "string") throw new TypeError("Expected a chart identity.");
      if (projection !== "visible" && projection !== "unfiltered") throw new TypeError("Expected visible or unfiltered chart projection.");
      const object = Object.hasOwn(state.document.sheetObjects, objectId) ? state.document.sheetObjects[objectId] : undefined;
      if (object?.kind !== "chart") return null;
      const chart = object.chart ?? {};
      const definition = projection === "unfiltered" ? {...chart, dataOptions: {...chart.dataOptions,
        includeFilteredRows: true, includeHiddenRows: true, includeHiddenColumns: true}} : chart;
      return readWorkbookChartData(state, object.sheetId, definition, limits, createCalculationBudget(limits), readEnvironmentNumeric(registry));
    },
    slicerMembers(objectId: string): Immutable<SlicerMembersSnapshot> | undefined {
      if (typeof objectId !== "string") throw new TypeError("Expected a slicer identity.");
      const object = Object.hasOwn(state.document.sheetObjects, objectId) ? state.document.sheetObjects[objectId] : undefined;
      if (object?.kind !== "slicer") return undefined;
      const pivotId = object.slicer.pivotTableIds[0], result = state.calculation.pivots[pivotId];
      if (!result) return undefined;
      const budget = createCalculationBudget(limits);
      budget.charge("maxCellReads", result.sourceSnapshot.fields.length);
      const field = result.sourceSnapshot.fields.find(field => field.id === object.slicer.fieldId);
      if (!field) return undefined;
      return readSlicerMembers({pivotId, field, records: result.sourceSnapshot.records, selectedMemberKeys: object.slicer.selectedMemberKeys}, budget, readEnvironmentNumeric(registry));
    },
    objects(sheetId: string): readonly WorkbookObjectSnapshot[] {
      requireSheet(sheetId);
      const budget = createCalculationBudget(limits), objects: WorkbookObjectSnapshot[] = [];
      for (const id in state.document.sheetObjects) {
        if (!Object.hasOwn(state.document.sheetObjects, id)) continue;
        budget.charge("maxCellReads", 1);
        const object = state.document.sheetObjects[id];
        if (object.sheetId !== sheetId) continue;
        budget.charge("maxMaterializedCells", 1); objects.push(object);
      }
      objects.sort((a, b) => {
        budget.charge("maxExpressionSteps", 1 + (a.zIndex === b.zIndex ? a.id.length + b.id.length : 0));
        return a.zIndex - b.zIndex || (a.id < b.id ? -1 : a.id > b.id ? 1 : 0);
      });
      return ownData(objects);
    },
    resolvedBorders(sheetId: string) {
      const sheet = requireSheet(sheetId);
      let resolved = borderViews.get(sheetId);
      if (!resolved) {
        const budget = readBudget(), entries: [string, Immutable<ResolvedBorder>][] = [];
        for (const [key, edge] of Object.entries(sheet.borderEdges)) {
          budget.charge("maxCellReads", 1); budget.charge("maxMaterializedCells", 1);
          entries.push([key, resolveBorder(edge, state.document.colorTheme)]);
        }
        resolved = ownData(Object.fromEntries(entries));
        borderViews.set(sheetId, resolved);
      }
      return resolved;
    },
    authoredFormat(sheetId: string, coord: Readonly<CellCoord>) {
      validateCoordinate(sheetId, coord);
      return withFormatReader(createCalculationBudget(limits), reader => reader.authoredFormat(sheetId, coord));
    },
    format(sheetId: string, coord: Readonly<CellCoord>) {
      validateCoordinate(sheetId, coord);
      return withFormatReader(createCalculationBudget(limits), reader => reader.read(sheetId, coord));
    },
    axisFormatRuns(sheetId: string, ranges: readonly Immutable<CellRange>[], maxRuns: number) {
      const sheet = requireSheet(sheetId), budget = createCalculationBudget(limits);
      if (!Number.isSafeInteger(maxRuns) || maxRuns < 0) throw new TypeError("Expected a nonnegative axis-format run limit.");
      for (const range of ranges) {
        if (!range || range.sheet !== undefined) throw new RangeError("Snapshot range must be local to its worksheet.");
        validateCoordinate(sheetId, range.start); validateCoordinate(sheetId, range.end);
      }
      return readAxisFormatRuns(sheet, ranges, maxRuns, budget, state.document.colorTheme, state.document.defaultTextColor);
    },
    formats(sheetId: string, range: Immutable<CellRange>) {
      const {top, bottom, left, right, budget} = prepareRegionRead(sheetId, range);
      return withFormatReader(budget, reader => {
        const entries: WorkbookCellFormatEntry[] = [];
        for (let row = top; row <= bottom; row++) for (let col = left; col <= right; col++) {
          entries.push({row, col, ...reader.read(sheetId, {row, col})});
        }
        return ownData(entries);
      });
    },
    sheet(sheetId: string): WorkbookSheetDetails {
      const sheet = requireSheet(sheetId);
      const retained = sheetViews.get(sheetId);
      if (retained) return retained;
      const view = ownData({id: sheet.id, name: sheet.name, rows: sheet.gridRows, columns: sheet.gridCols,
        defaultRowHeight: resolveWorksheetDefaultRowHeight(sheet),
        visibility: sheet.visibility ?? "visible", showGridlines: sheet.showGridlines ?? true, showZeros: sheet.showZeros ?? true,
        zoom: sheet.zoom ?? WORKSHEET_ZOOM_DEFAULT,
        tabColor: sheet.tabColor ?? null, frozenRows: sheet.frozenRows ?? 0, frozenColumns: sheet.frozenColumns ?? 0,
        borderEdges: sheet.borderEdges, merges: sheet.merges, columnWidths: sheet.columnWidths, rowHeights: sheet.rowHeights,
        hiddenRows: sheet.hiddenRows ?? {}, hiddenColumns: sheet.hiddenColumns ?? {},
        filteredRows: readSheetFilteredRows(state.document, sheetId) ?? {},
        rowGroups: sheet.rowGroups ?? [], columnGroups: sheet.columnGroups ?? [], filters: sheet.filters ?? {},
        conditionalFormats: sheet.conditionalFormats ?? [], dataValidationRules: sheet.dataValidationRules ?? [],
        ...(sheet.printSettings === undefined ? {} : {printSettings: sheet.printSettings}),
        ...(sheet.protection === undefined ? {} : {protection: sheet.protection}),
      });
      sheetViews.set(sheetId, view);
      return view;
    },
    cell(sheetId: string, coord: Readonly<CellCoord>) {
      const sheet = validateCoordinate(sheetId, coord);
      const key = `${coord.row},${coord.col}`;
      const retained = cellViews.get(sheetId)?.get(key);
      if (retained) return retained;
      // A read has its own bounded work. Repeated reads never consume a future
      // command's allowance or depend on which other snapshot cells were read.
      const cell = readCandidateCell({cells: sheet.cells, calculated: state.calculation.cells[sheetId] ?? null,
        generated: state.calculation.generated[sheetId]}, coord.row, coord.col, readBudget());
      if (cell === undefined) return undefined;
      const view = storeDomainData(cell);
      let views = cellViews.get(sheetId);
      if (!views) {views = createWeakValueCache<string, WorkbookCellSnapshot>(); cellViews.set(sheetId, views);}
      views.set(key, view);
      return view;
    },
    referenceCells(areas: readonly WorkbookReferenceArea[]) {
      const budget = createCalculationBudget(limits);
      return readReferenceCells(areas, limits, budget, {
        sheetSize(id) {
          const sheet = Object.hasOwn(state.document.sheets, id) ? state.document.sheets[id] : undefined;
          return sheet ? {rows: sheet.gridRows, cols: sheet.gridCols} : undefined;
        },
        readCell(id, row, col) {
          const cell = readCandidateCell({cells: state.document.sheets[id].cells, calculated: state.calculation.cells[id] ?? null,
            generated: state.calculation.generated[id]}, row, col, budget);
          return cell === undefined ? undefined : storeDomainData(cell);
        },
      });
    },
    nonBlankCells(sheetId: string, ranges: readonly Immutable<CellRange>[], maxCells = traversalLimits.maxArrayCells, filter?: WorkbookNonBlankCellFilter) {
      const sheet = requireSheet(sheetId), budget = readBudget();
      if (!Number.isSafeInteger(maxCells) || maxCells < 1) throw new TypeError("Expected a positive cell limit.");
      for (const range of ranges) {
        budget.charge("maxExpressionSteps", 1);
        if (!range || range.sheet !== undefined) throw new RangeError("Snapshot cell range must be local to its worksheet.");
        validateCoordinate(sheetId, range.start); validateCoordinate(sheetId, range.end);
      }
      const source = {rowFormats: sheet.rowFormats, columnFormats: sheet.columnFormats, cells: sheet.cells, calculated: state.calculation.cells[sheetId] ?? null, generated: state.calculation.generated[sheetId]};
      const ownedFilter = filter === undefined ? undefined : ownData(filter);
      if (ownedFilter) for (const range of ownedFilter.includeRanges ?? []) {
        budget.charge("maxExpressionSteps", 1);
        if (!range || range.sheet !== undefined) throw new RangeError("Filter ranges must be local to the worksheet.");
        validateCoordinate(sheetId, range.start); validateCoordinate(sheetId, range.end);
      }
      return readNonBlankCells(source, ranges, Math.min(maxCells, serialization ? sheet.gridRows * sheet.gridCols : limits.maxArrayCells), budget,
        ownedFilter === undefined ? undefined : createNonBlankCellFilter(source, ownedFilter, budget, {rows: sheet.gridRows, columns: sheet.gridCols}));
    },
    cellLayoutFacts(sheetId: string, range: Immutable<CellRange>) {
      const {sheet, top, bottom, left, right, budget} = prepareRegionRead(sheetId, range);
      return readCellLayoutFacts({cells: sheet.cells, calculated: state.calculation.cells[sheetId] ?? null,
        generated: state.calculation.generated[sheetId]}, top, left, bottom, right, budget);
    },
    cells(sheetId: string, range: Immutable<CellRange>) {
      const {sheet, top, bottom, left, right, budget} = prepareRegionRead(sheetId, range);
      const entries: WorkbookCellEntry[] = [];
      const source = {cells: sheet.cells, calculated: state.calculation.cells[sheetId] ?? null,
        generated: state.calculation.generated[sheetId]};
      for (let row = top; row <= bottom; row++) for (let col = left; col <= right; col++) {
        const cell = readCandidateCell(source, row, col, budget);
        if (cell !== undefined) entries.push({row, col, cell: storeDomainData(cell)});
      }
      return ownData(entries);
    },
  });
  snapshotContents.set(snapshot, content);
  return snapshot;
}
