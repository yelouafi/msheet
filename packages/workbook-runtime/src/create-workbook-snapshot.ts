import { readFindCells, type WorkbookFindOptions, type WorkbookFindMatch } from "./read-find-cells";
import { readSpecialCellRanges, type WorkbookSpecialCellKind, type WorkbookSpecialCellOptions } from "./read-special-cell-ranges";
import { readNonBlankCells } from "./read-nonblank-cells";
import { readVisibleRanges } from "./read-visible-ranges";
import { readUsedRange } from "./read-used-range";
import { readCurrentRegion } from "./read-current-region";
import { readWorkbookMergeOptions, type WorkbookMergeOptions } from "./read-workbook-merge";
import { readWorkbookChartData } from "./read-workbook-chart-data";
import type { WorkbookChartData, WorkbookChartProjection } from "./model/chart-read";
import { readReferenceCells, type WorkbookReferenceArea, type WorkbookReferenceCells } from "./read-reference-cells";
import { resolveStaticNamedReference, type StaticNamedReference } from "./features/static-named-reference";
import type { WorkbookCellSnapshot } from "./model/reference-read";
import type { SheetObject } from "./model/chart";
import { readSlicerMembers, type SlicerMembersSnapshot } from "./features/slicer-members";
import type { CellCoord, CellFormat, CellRange, NamedRange, Worksheet } from "@msheet/core/types";
import type { AuthoredTable as SpreadsheetTable } from "./model/workbook";
import { readCandidateCell } from "./features/candidate-cell";
import { createCandidateFormatReader } from "./create-candidate-format-reader";
import { exportWorkbookDocument } from "./export-workbook-document";
import type { WorkbookDocument } from "./workbook-document";
import type { FormulaFunctionRegistryReadView } from "@msheet/formula-language";
import { ownData, type Immutable } from "./internal/owned-data";
import type { Version } from "./internal/version-store";
import { CalculationLimitError, createCalculationBudget, type CalculationLimits } from "./model/calculation-limits";
import { storeDomainData } from "./model/domain-data";
import type { AuthoredRangeFilter, WorkbookSettings, WorkbookState } from "./model/workbook";

export type WorkbookObjectSnapshot = Immutable<SheetObject>;

export type { WorkbookCellSnapshot } from "./model/reference-read";
export interface WorkbookCellFormatSnapshot {
  readonly format?: Immutable<CellFormat>;
  /** Content suppressed by table presentation (for example a hidden header). */
  readonly hidden: boolean;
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
  readonly showGridlines: boolean;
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
  findCells(options: WorkbookFindOptions): readonly WorkbookFindMatch[];
  /** Owned format-neutral data for host persistence and adapters. */
  document(): Immutable<WorkbookDocument>;
  readonly revision: number;
  readonly sheets: readonly WorkbookSheetSnapshot[];
  readonly settings: Immutable<WorkbookSettings>;
  readonly customColors: readonly string[];
  readonly tables: Immutable<Record<string, SpreadsheetTable>>;
  readonly namedRanges: Immutable<Record<string, NamedRange>>;
  /** Rectangles and qualified absolute reference expressions only. Computed or
   * relative names return an explicit unresolved result; no cell evaluation. */
  staticNamedReference(sheetId: string, name: string): Immutable<StaticNamedReference>;
  /** Owned object metadata from this version; no renderer geometry is derived. */
  object(objectId: string): WorkbookObjectSnapshot | undefined;
  /** Semantic chart data from this version; null for missing/non-chart/unresolved objects. */
  chartData(objectId: string, projection?: WorkbookChartProjection): Immutable<WorkbookChartData> | null;
  /** Members of the first connected report's retained source, in source order. */
  slicerMembers(objectId: string): Immutable<SlicerMembersSnapshot> | undefined;
  /** Worksheet objects in stacking order, with identity as a stable tie-breaker. */
  objects(sheetId: string): readonly WorkbookObjectSnapshot[];
  sheet(sheetId: string): WorkbookSheetDetails;
  /** Contiguous data region bounded by blank rows/columns; one shared read budget. */
  specialCellRanges(sheetId: string, ranges: readonly Immutable<CellRange>[], kind: WorkbookSpecialCellKind, options?: WorkbookSpecialCellOptions): readonly Immutable<CellRange>[];
  visibleRanges(sheetId: string, ranges: readonly Immutable<CellRange>[]): readonly Immutable<CellRange>[];
  usedRange(sheetId: string): Immutable<CellRange> | null;
  currentRegion(sheetId: string, coord: Readonly<CellCoord>): Immutable<CellRange> | null;
  /** Durable report identity only when the range exactly covers its retained result. */
  pivotResultForRange(sheetId: string, range: Immutable<CellRange>): {readonly kind: "pivotTableResult"; readonly pivotTableId: string} | null;
  /** Merge eligibility and explicit covered-data disposition for a local range. */
  mergeOptions(sheetId: string, range: Immutable<CellRange>): Immutable<WorkbookMergeOptions>;
  /** Authored/table/conditional styling evaluated against this version. */
  format(sheetId: string, coord: Readonly<CellCoord>): WorkbookCellFormatSnapshot;
  /** Dense row-major formatting for a local inclusive rectangle, including
   * blank cells. Evaluation caches and a shared budget live only for this read. */
  formats(sheetId: string, range: Immutable<CellRange>): readonly WorkbookCellFormatEntry[];
  /** Authored and calculated/generated content; effective styling is a separate read. */
  cell(sheetId: string, coord: Readonly<CellCoord>): WorkbookCellSnapshot | undefined;
  /** Row-major nonempty cells in a local inclusive rectangle. Bounds may be
   * reversed. Work is bounded by the requested area, including blank cells. */
  cells(sheetId: string, range: Immutable<CellRange>): readonly WorkbookCellEntry[];
  /** Row-major cells with non-null values in the union of local ranges. Sparse
   * authored, calculated and generated layers share one bounded read budget. */
  nonBlankCells(sheetId: string, ranges: readonly Immutable<CellRange>[], maxCells?: number): readonly WorkbookCellEntry[];
  /** Dense reads preserving exact area order, boundaries, and blank positions. */
  referenceCells(areas: readonly WorkbookReferenceArea[]): readonly Immutable<WorkbookReferenceCells>[];
}

/** Read authority over one published version. No stores, editors, calculation
 * caches, identity allocators or command preparation capabilities escape. */
export function createWorkbookSnapshot(version: Version<WorkbookState>, limits: CalculationLimits, registry: FormulaFunctionRegistryReadView): WorkbookSnapshot {
  const {state, revision} = version;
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
  return Object.freeze({revision, sheets,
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
        generated: state.calculation.generated[sheetId]}, sheet.dataValidationRules ?? [], ranges, kind, options, budget);
    },
    visibleRanges(sheetId: string, ranges: readonly Immutable<CellRange>[]) {
      const sheet = requireSheet(sheetId), budget = createCalculationBudget(limits);
      for (const range of ranges) {
        budget.charge("maxExpressionSteps", 1);
        if (!range || range.sheet !== undefined) throw new RangeError("Snapshot range must be local to its worksheet.");
        validateCoordinate(sheetId, range.start); validateCoordinate(sheetId, range.end);
      }
      return readVisibleRanges({...sheet, filteredRows: state.calculation.filteredRows[sheetId]}, ranges, budget);
    },
    usedRange(sheetId: string) {
      const sheet = requireSheet(sheetId);
      return readUsedRange(sheet, {cells: sheet.cells, calculated: state.calculation.cells[sheetId] ?? null,
        generated: state.calculation.generated[sheetId]}, createCalculationBudget(limits));
    },
    currentRegion(sheetId: string, coord: Readonly<CellCoord>) {
      const sheet = validateCoordinate(sheetId, coord);
      return readCurrentRegion({cells: sheet.cells, calculated: state.calculation.cells[sheetId] ?? null,
        generated: state.calculation.generated[sheetId]}, coord, {rows: sheet.gridRows, cols: sheet.gridCols}, createCalculationBudget(limits));
    },
    mergeOptions: (sheetId: string, range: Immutable<CellRange>) => readWorkbookMergeOptions(state, sheetId, range, createCalculationBudget(limits)),
    document: () => exportWorkbookDocument(state, createCalculationBudget(limits)),
    settings: state.document.settings, customColors: state.document.customColors,
    tables: state.document.tables, namedRanges: state.document.namedRanges,
    staticNamedReference(sheetId: string, name: string) {
      return resolveStaticNamedReference(state.document.namedRanges, state.document.sheets, sheetId, name, createCalculationBudget(limits));
    },
    object(objectId: string): WorkbookObjectSnapshot | undefined {
      if (typeof objectId !== "string") throw new TypeError("Expected a sheet object identity.");
      return Object.hasOwn(state.document.sheetObjects, objectId) ? state.document.sheetObjects[objectId] : undefined;
    },
    chartData(objectId: string, projection: WorkbookChartProjection = "visible"): Immutable<WorkbookChartData> | null {
      if (typeof objectId !== "string") throw new TypeError("Expected a chart identity.");
      if (projection !== "visible" && projection !== "unfiltered") throw new TypeError("Expected visible or unfiltered chart projection.");
      const object = Object.hasOwn(state.document.sheetObjects, objectId) ? state.document.sheetObjects[objectId] : undefined;
      if (object?.kind !== "chart") return null;
      const chart = object.chart ?? {};
      const definition = projection === "unfiltered" ? {...chart, dataOptions: {...chart.dataOptions,
        includeFilteredRows: true, includeHiddenRows: true, includeHiddenColumns: true}} : chart;
      return readWorkbookChartData(state, object.sheetId, definition, limits, createCalculationBudget(limits));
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
      return readSlicerMembers({pivotId, field, records: result.sourceSnapshot.records, selectedMemberKeys: object.slicer.selectedMemberKeys}, budget);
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
    format(sheetId: string, coord: Readonly<CellCoord>) {
      validateCoordinate(sheetId, coord);
      return createCandidateFormatReader(state, registry, new Date(state.evaluation.time), createCalculationBudget(limits), limits).read(sheetId, coord);
    },
    formats(sheetId: string, range: Immutable<CellRange>) {
      const {top, bottom, left, right, budget} = prepareRegionRead(sheetId, range);
      const reader = createCandidateFormatReader(state, registry, new Date(state.evaluation.time), budget, limits);
      const entries: WorkbookCellFormatEntry[] = [];
      for (let row = top; row <= bottom; row++) for (let col = left; col <= right; col++) {
        entries.push({row, col, ...reader.read(sheetId, {row, col})});
      }
      return ownData(entries);
    },
    sheet(sheetId: string): WorkbookSheetDetails {
      const sheet = requireSheet(sheetId);
      return ownData({id: sheet.id, name: sheet.name, rows: sheet.gridRows, columns: sheet.gridCols,
        visibility: sheet.visibility ?? "visible", showGridlines: sheet.showGridlines ?? true,
        tabColor: sheet.tabColor ?? null, frozenRows: sheet.frozenRows ?? 0, frozenColumns: sheet.frozenColumns ?? 0,
        borderEdges: sheet.borderEdges, merges: sheet.merges, columnWidths: sheet.columnWidths, rowHeights: sheet.rowHeights,
        hiddenRows: sheet.hiddenRows ?? {}, hiddenColumns: sheet.hiddenColumns ?? {},
        filteredRows: state.calculation.filteredRows[sheetId] ?? {},
        rowGroups: sheet.rowGroups ?? [], columnGroups: sheet.columnGroups ?? [], filters: sheet.filters ?? {},
        conditionalFormats: sheet.conditionalFormats ?? [], dataValidationRules: sheet.dataValidationRules ?? [],
        ...(sheet.printSettings === undefined ? {} : {printSettings: sheet.printSettings}),
        ...(sheet.protection === undefined ? {} : {protection: sheet.protection}),
      });
    },
    cell(sheetId: string, coord: Readonly<CellCoord>) {
      const sheet = validateCoordinate(sheetId, coord);
      // A read has its own bounded work. Repeated reads never consume a future
      // command's allowance or depend on which other snapshot cells were read.
      const cell = readCandidateCell({cells: sheet.cells, calculated: state.calculation.cells[sheetId] ?? null,
        generated: state.calculation.generated[sheetId]}, coord.row, coord.col, createCalculationBudget(limits));
      return cell === undefined ? undefined : storeDomainData(cell);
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
    nonBlankCells(sheetId: string, ranges: readonly Immutable<CellRange>[], maxCells = limits.maxArrayCells) {
      const sheet = requireSheet(sheetId), budget = createCalculationBudget(limits);
      if (!Number.isSafeInteger(maxCells) || maxCells < 1) throw new TypeError("Expected a positive cell limit.");
      for (const range of ranges) {
        budget.charge("maxExpressionSteps", 1);
        if (!range || range.sheet !== undefined) throw new RangeError("Snapshot cell range must be local to its worksheet.");
        validateCoordinate(sheetId, range.start); validateCoordinate(sheetId, range.end);
      }
      return readNonBlankCells({cells: sheet.cells, calculated: state.calculation.cells[sheetId] ?? null,
        generated: state.calculation.generated[sheetId]}, ranges, Math.min(maxCells, limits.maxArrayCells), budget);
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
}
